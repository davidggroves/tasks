/* Tasks app — shared application core
 * Personalization belongs in window.TASK_APP_CONFIG, loaded before this file.
 */
(() => {
  'use strict';

  const CFG = window.TASK_APP_CONFIG;
  if (!CFG) throw new Error('TASK_APP_CONFIG must be loaded before app.js');

  const APP_VERSION = CFG.appVersion || 'dev';
  const CLIENT_ID = CFG.clientId || '';
  const SPREADSHEET_ID = CFG.sheets?.tasks || '';
  const TAXONOMY_SHEET_ID = CFG.sheets?.taxonomy || '';
  const BOARD_SHEET_ID = CFG.sheets?.board || '';
  const TASK_RANGE = CFG.ranges?.tasks || 'A:J';
  const TAXONOMY_RANGE = CFG.ranges?.taxonomy || 'A:E';
  const BOARD_RANGE = CFG.ranges?.board || 'A:J';
  const RECURRING_RANGE = CFG.ranges?.recurring || "'Recurring Completions'!A:B";
  const SCOPES = 'https://www.googleapis.com/auth/spreadsheets';
  const PREFIX = (CFG.storagePrefix || 'tasks_app').replace(/[^a-z0-9_-]/gi, '_').toLowerCase();

  const CACHE_KEY = `${PREFIX}_tasks_cache`;
  const TAXONOMY_CACHE_KEY = `${PREFIX}_taxonomy_cache`;
  const BOARD_CACHE_KEY = `${PREFIX}_board_cache`;
  const RECURRING_CACHE_KEY = `${PREFIX}_recurring_completions_cache`;
  const QUEUE_KEY = `${PREFIX}_tasks_pending_writes`;
  const TOKEN_KEY = `${PREFIX}_tasks_token_cache`;
  const VIEW_KEY = `${PREFIX}_last_view_v1`;
  const TRAVEL_CACHE_KEY = `${PREFIX}_travel_queue_cache`;
  const TRAVEL_SUMMARIES_CACHE_KEY = `${PREFIX}_travel_daily_summaries_cache`;
  const TRAVEL_BACKGROUND_CACHE_KEY = `${PREFIX}_travel_background_cache_v1`;
  const TRAVEL_BACKGROUND_RANGE = CFG.ranges?.travelBackground || "'Travel Background'!A:J";
  const TRAVEL_PENDING_KEY = `${PREFIX}_travel_pending_writes`;
  const TRAVEL_RANGE = CFG.ranges?.travel || "'Travel Queue'!A:Q";
  const TRAVEL_SUMMARIES_RANGE = CFG.ranges?.travelSummaries || "'Travel Daily Summaries'!A:H";
  const TRAVEL_LOG_SHEET_ID = 160892902;
  const TRAVEL_LISTS_RANGE = "'Travel Lists'!A:E"; // Activity log in the canonical Tasks workbook

  let activeTab = 'tasks';
  let travelTag = 'Japan';
  let travelItems = [];
  let travelLists = []; // shared trip-level Active/Archived status
  let travelArchiveBrowser = false;
  let travelBackground = [];
  let travelBackgroundLoaded = false;
  let activeSpeech = null;
  let travelSummaries = []; // pre-authored, read-only daily travel overviews
  let travelFocus = 'all';
  let travelShowCompleted = false;
  let travelDailyOpen = {};
  let travelDate = ''; // yyyy-mm-dd, date selection persisted on this device
  let domainFirst = 'Work';
  let sortMode = 'priority';
  let boardMode = 'tracked';
  let tokenClient = null;
  let accessToken = null;
  let tasks = [];
  let taxonomy = {};
  let taxonomyParent = {};
  let board = [];
  let recurringCompletions = [];
  let detailTask = null;

  function escapeHtml(s) {
    return String(s || '').replace(/[&<>"']/g, ch => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#039;'}[ch]));
  }

  function injectShell() {
    document.documentElement.style.setProperty('--app-accent', CFG.themeColor || '#0d8c72');
    document.title = `${CFG.appName || 'Tasks'} (${APP_VERSION})`;
    document.head.insertAdjacentHTML('beforeend', `
      <meta name="theme-color" content="${escapeHtml(CFG.themeColor || '#0d8c72')}">
      <meta name="apple-mobile-web-app-capable" content="yes">
      <meta name="apple-mobile-web-app-status-bar-style" content="default">
      <link rel="manifest" href="./manifest.json">
      <link rel="apple-touch-icon" href="./icon-192.png">
      <style>
        *{box-sizing:border-box;margin:0;padding:0} body{font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',sans-serif;background:#f5f4f0;color:#1a1a18;padding:1.25rem 1rem 3rem;max-width:640px;margin:0 auto}
        h1{font-size:18px;font-weight:600;margin-bottom:2px}.app-header{display:flex;align-items:center;gap:12px;margin-bottom:2px}.app-image{width:52px;height:52px;object-fit:cover;border-radius:10px;flex-shrink:0}
        #status{font-size:12px;color:#999;margin-bottom:1rem;min-height:16px}#version-tag{font-size:11px;color:#bbb;margin-bottom:4px}#connect-btn{background:var(--app-accent);color:#fff;border:none;border-radius:8px;padding:10px 16px;font-size:14px;font-weight:500;cursor:pointer;margin-bottom:1rem}
                 .daily-overview-card{border:1px solid #d7e2dc;border-radius:12px;background:#eef5f1;padding:17px 16px 14px;margin:7px 0 14px}.daily-overview-eyebrow{font-size:10px;font-weight:700;letter-spacing:.1em;text-transform:uppercase;color:#4f7a6b;margin-bottom:5px}.daily-overview-title{font-size:20px;font-weight:700;line-height:1.25;margin-bottom:10px}.daily-overview-text{font-size:13.5px;line-height:1.6;white-space:pre-wrap}.daily-overview-watch{font-size:12px;line-height:1.5;margin-top:12px;border-top:1px solid #cbdad0;padding-top:10px}.daily-overview-watch strong{color:#a63c31}.daily-overview-empty{font-size:12px;color:#777;margin:9px 0 13px}.daily-overview-subheading{font-size:12px;font-weight:700;margin:15px 0 6px;color:#555;text-transform:uppercase;letter-spacing:.07em} .travel-toolbar{display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:12px}.travel-toolbar input[type=date]{font:inherit;font-size:13px;min-width:148px;padding:6px 8px;border:1px solid #d0cfc8;border-radius:8px;background:#fff;color:inherit}.travel-view-btn.active{background:var(--app-accent);color:#fff;border-color:var(--app-accent)}.travel-card.skipped{opacity:.48;border-style:dashed}.travel-card.skipped .travel-title{text-decoration:line-through}.travel-outcome{font-size:11px;color:#777;margin-top:5px}.travel-action-row{display:flex;gap:7px;flex-wrap:wrap}.travel-action-row button.skip{border-color:#d0a79f;color:#ac4c3f}.travel-summary{font-size:12px;color:#777;margin:6px 0 12px}.travel-overview-toggle{display:block;width:100%;text-align:left;border:1px solid #d7e2dc;border-radius:9px;padding:10px 12px;margin:6px 0;font:inherit;font-size:13px;font-weight:650;background:transparent;color:inherit;cursor:pointer}.travel-completed-toggle{font-size:12px;display:flex;align-items:center;gap:5px}.travel-completed-toggle input{accent-color:var(--app-accent)}.travel-jump-focus{outline:3px solid var(--app-accent);outline-offset:2px}.travel-toolbar select,.travel-toolbar button{font:inherit;font-size:13px;padding:7px 10px;border:1px solid #d0cfc8;border-radius:9px;background:#fff;color:inherit}.travel-day{font-size:12px;font-weight:700;margin:18px 0 5px;color:#777}.travel-card{display:flex;gap:11px;align-items:flex-start;background:#fff;border:1px solid #e1dfd8;border-radius:11px;padding:12px;margin:7px 0}.travel-card input{width:21px;height:21px;accent-color:var(--app-accent);flex-shrink:0}.travel-card.done{opacity:.48}.travel-card.done .travel-title{text-decoration:line-through}.travel-card.progress,.travel-card.warning{border-left:4px solid #c73131;background:#fff0ef}.travel-title{display:flex;align-items:flex-start;gap:10px;font-weight:700;font-size:18px;line-height:1.35;margin:8px 0 4px}.travel-activity-icon{font-size:24px;line-height:1;flex:0 0 28px;text-align:center;margin-top:1px}.travel-activity-name{flex:1;min-width:0}.travel-when{font-size:21px;line-height:1.2;color:#111;font-weight:750;margin-bottom:6px;font-variant-numeric:tabular-nums}.travel-relative{font-size:13px;font-weight:700;color:#6a4730;margin-bottom:7px}.travel-relative.urgent{color:#b42318}.travel-archive-browser{display:flex;flex-wrap:wrap;gap:7px;margin:8px 0 14px}.travel-archive-browser button{padding:8px 11px;border:1px solid #aaa;border-radius:8px;background:transparent;color:inherit}.travel-detail{font-size:12px;line-height:1.45;margin-top:7px;white-space:pre-wrap}.travel-link{display:inline-block;margin-top:7px;font-size:12px;color:#097b71}.travel-state{font-size:11px;color:#a22;font-weight:600;margin-top:4px}.travel-card button{background:transparent;border:1px solid #bbb;border-radius:6px;font:inherit;font-size:11px;padding:4px 7px;margin-top:8px;color:inherit}.tab-bar{display:flex;gap:6px;margin-bottom:.75rem}.tab-bar button{font-size:13px;padding:6px 14px;border:1px solid #d0cfc8;border-radius:20px;background:#fff;cursor:pointer;color:#555;font-family:inherit}.tab-bar button.active{background:#1a1a18;color:#fff;border-color:#1a1a18}
        #sort-controls,#board-controls{display:flex;gap:6px;margin-bottom:1rem;flex-wrap:wrap}#sort-controls button,#board-controls button{font-size:12px;padding:5px 12px;border:1px solid #d0cfc8;border-radius:16px;background:#f0f0ee;cursor:pointer;color:#666;font-family:inherit}#sort-controls button.active,#board-controls button.active{background:var(--app-accent);color:#fff;border-color:var(--app-accent)}
        .group-head{font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.08em;color:#888;margin:1.2rem 0 .4rem;padding-bottom:4px;border-bottom:1.5px solid #d0cfc8}.subhead{font-size:12px;font-weight:600;color:#666;margin:.6rem 0 .15rem 4px}
        .item{display:flex;align-items:flex-start;gap:10px;padding:10px 4px;border-bottom:.5px solid #e8e6df;cursor:pointer}.item input[type=checkbox]{width:18px;height:18px;margin-top:2px;flex-shrink:0;accent-color:var(--app-accent)}.content{flex:1;min-width:0}.label{font-size:14px;font-weight:500}.item.done .label{color:#aaa;text-decoration:line-through}.proj{font-size:11.5px;color:#999;margin-top:2px}.priority-tag{font-weight:600}.due-col{margin-left:auto;font-size:11.5px;color:#999;white-space:nowrap;padding-top:2px;flex-shrink:0}.due-col.overdue{color:#d32f2f;font-weight:700}.today-btn{width:16px;height:16px;border-radius:50%;border:1.5px solid #ccc;margin-top:2px;flex-shrink:0;cursor:pointer;background:transparent}.today-btn.active{background:var(--app-accent);border-color:var(--app-accent)}.note-flag{font-size:12px;margin-left:2px}.empty{font-size:13px;color:#999;padding:2rem 0;text-align:center}
        .board-card{border:1px solid #e0dfd8;border-radius:8px;padding:10px 12px;margin-bottom:8px;border-left:3px solid #ccc}.board-card.priority-high{border-left-color:#c0392b}.board-card.priority-medium{border-left-color:#e67e22}.board-card.priority-low{border-left-color:#ccc}.board-card.untracked{opacity:.6;border-left-color:#ddd}.board-head{display:flex;justify-content:space-between;align-items:center;margin-bottom:3px}.board-code{font-size:10.5px;color:#999}.board-stage{font-size:9px;font-weight:700;text-transform:uppercase;color:#888;background:#f0f0ee;padding:2px 6px;border-radius:3px}.board-name{font-size:14px;font-weight:600;margin-bottom:3px}.board-next{font-size:12.5px;color:#444;margin-bottom:4px}.board-track{position:relative;height:4px;background:#eee;border-radius:2px;margin:6px 0 2px}.board-marker{position:absolute;top:-3px;width:10px;height:10px;border-radius:50%;background:var(--app-accent);transform:translateX(-50%)}.board-date{font-size:10.5px;color:#999;margin-bottom:4px}.board-notes{font-size:11.5px;color:#888;line-height:1.4}
        #task-modal{display:none;position:fixed;inset:0;background:rgba(0,0,0,.4);align-items:flex-end;justify-content:center;z-index:50}.modal-box{background:#fff;width:100%;max-width:640px;border-radius:14px 14px 0 0;padding:1rem 1rem 1.25rem;max-height:82%;overflow-y:auto}.modal-title{font-size:16px;font-weight:650;margin-bottom:8px}.detail-meta{font-size:12px;color:#777;margin-bottom:10px}.detail-section{margin-top:10px}.detail-label{font-size:10px;text-transform:uppercase;letter-spacing:.06em;color:#999;font-weight:700;margin-bottom:4px}.detail-text{font-size:13.5px;line-height:1.45;white-space:pre-wrap;background:#f5f4f0;border-radius:8px;padding:9px 10px}.detail-empty{color:#aaa;font-style:italic}.detail-actions{display:flex;justify-content:flex-end;gap:8px;margin-top:12px;flex-wrap:wrap}.detail-actions button{font-size:14px;padding:8px 14px;border-radius:8px;border:none;cursor:pointer;font-family:inherit}.secondary{background:#f0f0ee;color:#555}.primary{background:var(--app-accent);color:#fff;font-weight:500}#task-modal-notes{width:100%;font-family:inherit;font-size:14px;border:1px solid #d0cfc8;border-radius:8px;padding:10px;resize:vertical;min-height:110px;background:#fff;color:inherit}
                 @media(prefers-color-scheme:dark){.daily-overview-card{background:#1f332b;border-color:#355446}.daily-overview-eyebrow{color:#a2c8b9}.daily-overview-watch{border-top-color:#355446}.daily-overview-subheading{color:#aaa}.travel-when{color:#f4f4f1}.travel-card{background:#252523;border-color:#373733}.travel-card.progress,.travel-card.warning{background:#392522;border-left-color:#e16559}.travel-toolbar select,.travel-toolbar button,.travel-toolbar input[type=date]{background:#252523;border-color:#555;color:#eee}.travel-link{color:#90d9d0}body{background:#1c1c1a;color:#e8e6df}.group-head{color:#888;border-bottom-color:#333}.item{border-bottom-color:#2e2e2b}.label{color:#e8e6df}.item.done .label{color:#666}.proj,.subhead{color:#888}.tab-bar button,#sort-controls button,#board-controls button{background:#252523;border-color:#333;color:#999}.tab-bar button.active{background:#e8e6df;color:#1a1a18;border-color:#e8e6df}.board-card{border-color:#333}.board-stage{background:#252523;color:#999}.board-name{color:#e8e6df}.board-next{color:#ccc}.modal-box{background:#1c1c1a}.detail-text,#task-modal-notes{background:#252523;color:#e8e6df;border-color:#333}.secondary{background:#252523;color:#aaa}}
        .travel-guide-tools{display:flex;flex-wrap:wrap;gap:8px;margin:8px 0}.travel-guide-tools button,.travel-card .travel-guide-tools button{font:inherit;font-size:13px;font-weight:650;border:1px solid #c8d9d3;border-radius:22px;background:#eef5f1;color:#17624d;padding:9px 13px;margin:0;min-height:40px;cursor:pointer}.travel-guide-dialog{position:fixed;inset:auto 0 0;margin:0 auto;width:100%;max-width:640px;max-height:90dvh;border:0;border-radius:18px 18px 0 0;background:#fff;color:#1a1a18;padding:0;overflow:auto;overscroll-behavior:contain;box-shadow:0 -10px 50px #0003}.travel-guide-dialog::backdrop{background:#0008}.travel-guide-header{position:sticky;top:0;background:inherit;display:flex;justify-content:space-between;align-items:center;padding:16px;border-bottom:1px solid #ddd;gap:12px;z-index:1}.travel-guide-header h2{font-size:20px;line-height:1.25}.travel-guide-dialog button{font:inherit;cursor:pointer;border:1px solid #c8d9d3;border-radius:9px;padding:10px 14px;background:#eef5f1;color:#17624d;font-weight:650}.travel-guide-body{padding:14px 16px calc(25px + env(safe-area-inset-bottom));font-size:15px;line-height:1.6}.travel-guide-entry{padding:13px 0;border-bottom:1px solid #ddd}.travel-guide-entry h3{font-size:17px;margin-bottom:7px;line-height:1.3}.travel-guide-label{font-weight:700;text-transform:uppercase;letter-spacing:.07em;font-size:10px;color:#507b6e;margin-bottom:5px}.travel-guide-read{white-space:pre-wrap;background:#eef5f1;padding:12px;border-radius:9px}.travel-guide-entry details{margin-top:10px}.travel-guide-entry summary{font-weight:650;cursor:pointer;padding:7px 0}.travel-guide-details{white-space:pre-wrap;margin:5px 0 10px}.travel-guide-sources{margin:10px 0;display:flex;flex-direction:column;gap:5px;font-size:12px;overflow-wrap:anywhere}.travel-guide-dialog a{color:#087b70}.travel-guide-japanese{font-size:20px;line-height:1.65;font-weight:550;overflow-wrap:anywhere;margin:9px 0}.travel-guide-caption{font-size:12px;color:#666;margin:6px 0 12px}.travel-guide-dialog [role=status]{font-size:12px;margin-top:5px}.travel-guide-entry button{min-height:44px}.travel-guide-dialog:focus{outline:none}
        @media(prefers-color-scheme:dark){.travel-guide-dialog{background:#222523;color:#eee}.travel-guide-header,.travel-guide-entry{border-color:#49504d}.travel-guide-tools button,.travel-card .travel-guide-tools button,.travel-guide-dialog button,.travel-guide-read{background:#203a30;border-color:#43665a;color:#cce8db}.travel-guide-label,.travel-guide-dialog a{color:#a2ded0}.travel-guide-caption{color:#bbb}}
        /* Constrain flex children so long URLs cannot enlarge Safari's layout viewport. */
        #travel-controls{flex-direction:column;align-items:stretch;gap:4px;min-width:0;width:100%}
        .travel-toolbar{width:100%;min-width:0;max-width:100%}
        .travel-toolbar>*{max-width:100%}
        .travel-card{width:100%;max-width:100%;min-width:0}
        .travel-card>div{flex:1 1 0%;min-width:0;max-width:100%;overflow-wrap:anywhere;word-break:normal}
        .travel-activity-name,.travel-detail,.daily-overview-text,.daily-overview-watch,.travel-guide-read,.travel-guide-details{min-width:0;max-width:100%;overflow-wrap:anywhere;word-break:normal}
        .travel-card a{overflow-wrap:anywhere;max-width:100%}
        #travel-master-guide{display:none;align-self:flex-start;margin:4px 0 6px}
        #travel-master-guide button{min-height:44px}
      </style>`);

    document.body.innerHTML = `
      <div class="app-header"><img src="${escapeHtml(CFG.icon || './icon.jpg')}" class="app-image" alt="App"><h1>${escapeHtml(CFG.appName || 'Tasks')}</h1></div>
      <div id="version-tag">App code: ${escapeHtml(APP_VERSION)}</div>
      <div id="status">Loading…</div><button id="connect-btn">Connect to Google</button>
      <div class="tab-bar"><button id="tab-tasks" class="active">Tasks</button><button id="tab-board">Board</button><button id="tab-travel">Travel</button></div>
      <div id="sort-controls"><button id="sort-domain">Work first</button><button id="sort-category">By Category</button><button id="sort-priority" class="active">By Priority</button></div>
      <div id="board-controls" style="display:none"><button id="board-tracked" class="active">Tracked Only</button><button id="board-all">All Categories</button></div>
      <div id="travel-controls" style="display:none">
        <div class="travel-toolbar"><label for="travel-tag">List</label><select id="travel-tag"></select><button id="travel-archive-action">Archive trip</button><button id="travel-view-next">Next Up ↓</button><label class="travel-completed-toggle"><input type="checkbox" id="travel-show-completed"> Show completed</label></div>
        <div id="travel-master-guide"></div><div id="travel-archive-browser" style="display:none"></div><div id="travel-day-controls" class="travel-toolbar"><button id="travel-day-prev" title="Previous planned day">◀</button><input id="travel-day-date" type="date" aria-label="Scroll to travel date"><button id="travel-day-next" title="Next planned day">▶</button><button id="travel-day-today">Trip today</button></div>
        
      </div>
       <div id="tasks"></div>
      <div id="task-modal"><div class="modal-box"><div class="modal-title" id="task-modal-title"></div><div class="detail-meta" id="task-modal-meta"></div><div class="detail-section"><div class="detail-label">Notes</div><textarea id="task-modal-notes" placeholder="Add task details…"></textarea></div><div class="detail-actions"><button id="task-notes-save" class="primary">Save notes</button><button id="task-modal-close" class="secondary">Close</button></div></div></div>`;
  }

  function saveCache(v){ localStorage.setItem(CACHE_KEY, JSON.stringify(v)); }
  function loadCache(){ const raw=localStorage.getItem(CACHE_KEY); return raw?JSON.parse(raw):[]; }
  function saveTaxonomyCache(v){ localStorage.setItem(TAXONOMY_CACHE_KEY, JSON.stringify(v)); }
  function loadTaxonomyCache(){ const raw=localStorage.getItem(TAXONOMY_CACHE_KEY); return raw?JSON.parse(raw):{}; }
  function queueWrite(row,column,value){ const q=JSON.parse(localStorage.getItem(QUEUE_KEY)||'[]'); q.push({row,column,value,ts:Date.now()}); localStorage.setItem(QUEUE_KEY,JSON.stringify(q)); }
  function getQueue(){ return JSON.parse(localStorage.getItem(QUEUE_KEY)||'[]'); }
  function clearQueue(){ localStorage.setItem(QUEUE_KEY,'[]'); }
  function saveToken(token,expiresInSec){ localStorage.setItem(TOKEN_KEY,JSON.stringify({token,expiry:Date.now()+expiresInSec*1000-60000})); }
  function loadValidToken(){ const raw=localStorage.getItem(TOKEN_KEY); if(!raw)return null; const {token,expiry}=JSON.parse(raw); return Date.now()<expiry?token:null; }
  function setStatus(msg){ document.getElementById('status').textContent=msg; }

  function saveView(){
    try{localStorage.setItem(VIEW_KEY,JSON.stringify({tab:activeTab,tag:travelTag,domainFirst,sortMode,boardMode,travelFocus,travelShowCompleted,travelDailyOpen,travelDate}));}catch(_){}
  }
  function restoreView(){
    try{const v=JSON.parse(localStorage.getItem(VIEW_KEY)||'{}');
      if(['tasks','board','travel'].includes(v.tab))activeTab=v.tab;
      if(typeof v.tag==='string'&&v.tag.trim())travelTag=v.tag;
      if(['Work','Personal'].includes(v.domainFirst))domainFirst=v.domainFirst;
      if(['priority','category'].includes(v.sortMode))sortMode=v.sortMode;
      if(['tracked','all'].includes(v.boardMode))boardMode=v.boardMode;
      if(['upcoming','all'].includes(v.travelFocus))travelFocus=v.travelFocus;
      if(typeof v.travelShowCompleted==='boolean')travelShowCompleted=v.travelShowCompleted;
      if(v.travelDailyOpen&&typeof v.travelDailyOpen==='object')travelDailyOpen=v.travelDailyOpen;
      if(/^\d{4}-\d{2}-\d{2}$/.test(v.travelDate||''))travelDate=v.travelDate;
    }catch(_){}
  }
  function travelCache(){try{return JSON.parse(localStorage.getItem(TRAVEL_CACHE_KEY)||'[]');}catch(_){return [];}}
  function travelSummariesCache(){try{return JSON.parse(localStorage.getItem(TRAVEL_SUMMARIES_CACHE_KEY)||'[]');}catch(_){return [];}}
  function findDailySummary(tag,date){return (travelSummaries.length?travelSummaries:travelSummariesCache()).find(x=>x.tag===tag&&x.date===date);}
  function listsCache(){try{return JSON.parse(localStorage.getItem(`${PREFIX}_travel_lists_cache`)||'[]');}catch(_){return [];}}
  function tripStatus(tag){return travelLists.find(x=>x.tag===tag)?.status||'Active';}
  async function fetchTravelLists(){
    if(!accessToken||!navigator.onLine){travelLists=listsCache();render();return;}
    try{
      const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${encodeURIComponent(TRAVEL_LISTS_RANGE)}`,{headers:{Authorization:`Bearer ${accessToken}`}});
      if(!res.ok)throw new Error('HTTP '+res.status);
      const data=await res.json();travelLists=(data.values||[]).slice(1).map((r,i)=>({row:i+2,tag:r[0]||'',status:r[1]||'Active',start:r[2]||'',end:r[3]||'',archivedAt:r[4]||''})).filter(x=>x.tag);
      localStorage.setItem(`${PREFIX}_travel_lists_cache`,JSON.stringify(travelLists));
    }catch(e){travelLists=listsCache();setStatus('Trip list sync failed: '+e.message);}
    render();
  }
  async function changeTripStatus(tag,newStatus){
    if(!accessToken||!navigator.onLine){setStatus('Connect to Google to archive or restore a trip.');return;}
    const trip=travelLists.find(x=>x.tag===tag);
    if(!trip){setStatus('Trip list record missing. Sync again first.');return;}
    if(newStatus==='Archived'&&!confirm(`Archive ${tag}? It will remain available under Archived trips.`))return;
    const at=newStatus==='Archived'?new Date().toISOString():'';
    try{
      const range=encodeURIComponent(`'Travel Lists'!B${trip.row}:E${trip.row}`);
      const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${range}?valueInputOption=RAW`,{method:'PUT',headers:{Authorization:`Bearer ${accessToken}`,'Content-Type':'application/json'},body:JSON.stringify({values:[[newStatus,trip.start,trip.end,at]]})});
      if(!res.ok)throw new Error('HTTP '+res.status);
      trip.status=newStatus;trip.archivedAt=at;
      localStorage.setItem(`${PREFIX}_travel_lists_cache`,JSON.stringify(travelLists));
      if(newStatus==='Archived'){travelArchiveBrowser=false;travelDate='';}
      else {travelTag=tag;travelArchiveBrowser=false;travelDate='';}
      saveView();render();setStatus(`${tag} ${newStatus==='Archived'?'archived':'restored'}.`);
    }catch(e){setStatus('Trip status update failed: '+e.message);}
  }
  function renderArchiveBrowser(){
    const box=document.getElementById('travel-archive-browser');box.innerHTML='';
    box.style.display=travelArchiveBrowser?'flex':'none';box.className='travel-archive-browser';
    if(!travelArchiveBrowser)return;
    const archived=travelLists.filter(x=>x.status==='Archived');
    if(!archived.length){box.textContent='No archived trips.';return;}
    for(const t of archived){const b=document.createElement('button');b.textContent=t.tag+' · View';b.addEventListener('click',()=>{travelTag=t.tag;travelArchiveBrowser=false;travelDate='';saveView();render();});box.appendChild(b);}
  }
  function zonedEpoch(date,time,tz){
    if(!date||!time)return null;
    const wall=Date.parse(`${date}T${time}:00Z`);if(!Number.isFinite(wall))return null;
    let guess=wall;const fmt=new Intl.DateTimeFormat('en-GB',{timeZone:tz||'UTC',year:'numeric',month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit',second:'2-digit',hourCycle:'h23'});
    try{for(let i=0;i<3;i++){const parts=Object.fromEntries(fmt.formatToParts(new Date(guess)).map(p=>[p.type,p.value]));const local=Date.UTC(Number(parts.year),Number(parts.month)-1,Number(parts.day),Number(parts.hour),Number(parts.minute),Number(parts.second));guess+=wall-local;}return guess;}catch(_){return wall;}
  }
  function relativeTravelTime(item){
    if(!item.start&&!item.startBy)return 'Time not specified';
    const ms=zonedEpoch(item.date,item.startBy||item.start,item.tz)-Date.now();
    const minutes=Math.round(Math.abs(ms)/60000),future=ms>=0;
    if(minutes<1)return 'Now';
    if(minutes<60)return future?`In ${minutes} min`:`${minutes} min overdue`;
    const hours=Math.round(minutes/60);
    if(minutes<1440)return future?`In ${hours} hr`:`${hours} hr overdue`;
    const days=Math.round(minutes/1440);
    return future?`In ${days} day${days===1?'':'s'}`:`${days} day${days===1?'':'s'} ago`;
  }
  function travelActivityIcon(item){
    const category=(item.category||'').trim().toLowerCase();
    const title=(item.title||'').trim().toLowerCase();
    // Categories are authoritative. In particular, Work must not inherit travel
    // or sports icons from substrings such as "train" in "training" or "ski" in "skills".
    if(category==='work'||category==='training'||category==='workshop'){
      return /\b(?:training|course|tutorial)\b/i.test(title)?'🧑‍🏫':'💼';
    }
    const mappings=[
      [/\b(?:flight|airplane|airport)\b/, '✈️'],
      [/\b(?:train|rail|railway|shinkansen|subway|metro)\b/, '🚆'],
      [/\b(?:bus|shuttle|coach)\b/, '🚌'],
      [/\b(?:transfer|transport|taxi|ride|uber|drive|car)\b/, '🚕'],
      [/\b(?:meal|dinner|lunch|breakfast|restaurant|food|coffee)\b/, '🍽️'],
      [/\b(?:hotel|lodging|accommodation|check.?in|check.?out)\b/, '🏨'],
      [/\b(?:ski|skiing|snowboard|snowboarding)\b/, '🎿'],
      [/\b(?:hike|hiking|walk|walking|trail)\b/, '🥾'],
      [/\b(?:ticket|reservation|booking)\b/, '🎟️'],
      [/\b(?:reminder|prepare|pack|checklist|task)\b/, '📋'],
      [/\b(?:ferry|boat|ship)\b/, '⛴️'],
      [/\b(?:shopping|buy|purchase)\b/, '🛍️'],
      [/\b(?:activity|sightseeing|visit|tour|museum|temple|attraction)\b/, '📍']
    ];
    // A generic Activity category can be specialized by its title.
    if(category==='activity'){
      for(const [pattern,icon] of mappings){if(pattern.test(title))return icon;}
    }
    for(const [pattern,icon] of mappings){if(pattern.test(category))return icon;}
    for(const [pattern,icon] of mappings){if(pattern.test(title))return icon;}
    return '📌';
  }

  function formatTravelDateTime(item){
    const day=new Date(item.date+'T12:00:00').toLocaleDateString('en-US',{weekday:'short',month:'short',day:'numeric'});
    const fmt=t=>t?new Date('2000-01-01T'+t+':00').toLocaleTimeString('en-US',{hour:'numeric',minute:'2-digit'}):'';
    const start=fmt(item.start),end=fmt(item.end);
    return `${day} · ${start||'Time TBD'}${end?' – '+end:''}`;
  }
  function pendingTravel(){try{return JSON.parse(localStorage.getItem(TRAVEL_PENDING_KEY)||'[]');}catch(_){return [];}}
  function savePendingTravel(q){localStorage.setItem(TRAVEL_PENDING_KEY,JSON.stringify(q));}
  function queueTravel(item,status,previous){
    const timestamp=new Date().toISOString(), actionLocal=travelNowInZone(item.tz);
    const event={key:`travel-${Date.now()}-${Math.random().toString(36).slice(2)}`,id:item.id,row:item.row,tag:item.tag,date:item.date,title:item.title,previous,status,timestamp,actionLocal};
    const q=pendingTravel();q.push(event);savePendingTravel(q);item.statusAt=timestamp;
  }
  function applyPendingTravel(items){
    const byId=new Map(items.map(x=>[x.id,x]));
    for(const x of pendingTravel()){const item=byId.get(x.id);if(item){item.status=x.status;item.statusAt=x.timestamp;}}
  }
  async function flushTravelQueue(){
    if(!accessToken||!navigator.onLine)return;
    const queued=pendingTravel();
    for(const x of queued){
      try{
        const rowData=values=>({values:values.map(value=>({userEnteredValue:{stringValue:String(value??'')}}))});
        const requests=[
          {updateCells:{start:{sheetId:160892901,rowIndex:x.row-1,columnIndex:9},rows:[rowData([x.status])],fields:'userEnteredValue'}},
          {updateCells:{start:{sheetId:160892901,rowIndex:x.row-1,columnIndex:16},rows:[rowData([x.timestamp])],fields:'userEnteredValue'}},
          {appendCells:{sheetId:TRAVEL_LOG_SHEET_ID,rows:[rowData([x.key,x.id,x.tag,x.date,x.title,x.previous,x.status,x.timestamp,x.actionLocal,'Grover Tasks app'])],fields:'userEnteredValue'}}
        ];
        const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}:batchUpdate`,{method:'POST',headers:{Authorization:`Bearer ${accessToken}`,'Content-Type':'application/json'},body:JSON.stringify({requests})});
        if(!res.ok)throw new Error('HTTP '+res.status);
        savePendingTravel(pendingTravel().filter(y=>y.key!==x.key));
      }catch(e){setStatus('Travel changes pending sync: '+e.message);return;}
    }
    if(queued.length)setStatus('Travel changes and history synced.');
  }
  async function fetchTravel(){
    if(!accessToken||!navigator.onLine){travelItems=travelCache();render();return;}
    try{
      const url=`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${encodeURIComponent(TRAVEL_RANGE)}`;
      const res=await fetch(url,{headers:{Authorization:`Bearer ${accessToken}`}});
      if(!res.ok)throw new Error('HTTP '+res.status);
      const data=await res.json();
      travelItems=(data.values||[]).slice(1).map((r,i)=>({row:i+2,id:r[0]||'',tag:r[1]||'',date:r[2]||'',start:r[3]||'',end:r[4]||'',startBy:r[5]||'',category:r[6]||'',title:r[7]||'',details:r[8]||'',status:r[9]||'Upcoming',link:r[10]||'',tz:r[11]||'Asia/Tokyo',order:Number(r[12]||0),source:r[13]||'',mapLink:r[15]||'',statusAt:r[16]||''})).filter(x=>x.id);
      applyPendingTravel(travelItems);
      localStorage.setItem(TRAVEL_CACHE_KEY,JSON.stringify(travelItems));
    }catch(e){travelItems=travelCache();setStatus('Travel sync failed: '+e.message);}
    render();
  }
  async function fetchTravelSummaries(){
    if(!accessToken||!navigator.onLine){travelSummaries=travelSummariesCache();render();return;}
    try{
      const url=`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${encodeURIComponent(TRAVEL_SUMMARIES_RANGE)}`;
      const res=await fetch(url,{headers:{Authorization:`Bearer ${accessToken}`}});
      if(!res.ok)throw new Error('HTTP '+res.status);
      const data=await res.json();
      travelSummaries=(data.values||[]).slice(1).map(r=>({tag:r[0]||'',date:r[1]||'',title:r[2]||'',overview:r[3]||'',watchouts:r[4]||'',tz:r[5]||'',source:r[6]||'',updated:r[7]||''})).filter(x=>x.tag&&/^\d{4}-\d{2}-\d{2}$/.test(x.date));
      localStorage.setItem(TRAVEL_SUMMARIES_CACHE_KEY,JSON.stringify(travelSummaries));
    }catch(e){travelSummaries=travelSummariesCache();setStatus('Daily summaries offline — showing cached data if available.');}
    render();
  }

  function parseTravelBackground(rows){
    return rows.slice(1).map(r=>{
      let sources=[];
      try{const v=JSON.parse(r[8]||'[]');if(Array.isArray(v))sources=v.filter(x=>Array.isArray(x)&&typeof x[0]==='string'&&typeof x[1]==='string'&&/^https?:\/\//i.test(x[1]));}catch(_){}
      return {tag:String(r[0]||''),date:String(r[1]||''),ids:String(r[2]||'').split(/\s+/).filter(Boolean),order:Number(r[3])||0,kind:String(r[4]||''),title:String(r[5]||''),read:String(r[6]||''),details:String(r[7]||''),sources,doc:String(r[9]||'')};
    }).filter(x=>x.tag&&x.title&&x.read&&x.details&&['Background','Phrase'].includes(x.kind)&&(!x.date||/^\d{4}-\d{2}-\d{2}$/.test(x.date))).sort((a,b)=>a.order-b.order);
  }
  function backgroundCache(){try{const x=JSON.parse(localStorage.getItem(TRAVEL_BACKGROUND_CACHE_KEY)||'[]');return Array.isArray(x)?x:[];}catch(_){return [];}}
  async function fetchTravelBackground(){
    if(!accessToken||!navigator.onLine){travelBackground=backgroundCache();render();return;}
    try{
      const res=await fetch('https://sheets.googleapis.com/v4/spreadsheets/'+SPREADSHEET_ID+'/values/'+encodeURIComponent(TRAVEL_BACKGROUND_RANGE),{headers:{Authorization:'Bearer '+accessToken},cache:'no-store'});
      if(!res.ok)throw new Error('HTTP '+res.status);
      const data=await res.json();travelBackground=parseTravelBackground(data.values||[]);travelBackgroundLoaded=true;
      try{localStorage.setItem(TRAVEL_BACKGROUND_CACHE_KEY,JSON.stringify(travelBackground));}catch(_){setStatus('Travel background loaded, but this device could not cache it.');}
    }catch(e){if(!travelBackgroundLoaded)travelBackground=backgroundCache();console.warn('Travel background sync:',e.message);}
    render();
  }
  function guideEntries(tag,date,kind,itemId){
    return travelBackground.filter(x=>x.tag===tag&&x.kind===kind&&(itemId?x.ids.includes(itemId)&&(!x.date||x.date===date):x.date===date));
  }
  function masterPhrases(tag){
    return travelBackground.filter(x=>x.tag===tag&&x.kind==='Phrase').sort((a,b)=>a.date.localeCompare(b.date)||a.order-b.order);
  }
  function renderMasterPhrases(tag){
    const panel=document.getElementById('travel-master-guide');panel.replaceChildren();
    const phrases=masterPhrases(tag);panel.style.display=phrases.length?'block':'none';if(!phrases.length)return;
    const tools=guideElement('div','travel-guide-tools');const b=guideElement('button','','🔊 All Japanese phrases ('+phrases.length+')');b.type='button';b.addEventListener('click',()=>openTravelGuide('Phrase','Japanese phrasebook',phrases));tools.appendChild(b);panel.appendChild(tools);
  }
  function dayGuideVisible(dayList,showCompleted){
    return showCompleted||dayList.some(x=>x.status!=='Done'&&x.status!=='Skipped');
  }
  function guideElement(tag,cls,text){
    const el=document.createElement(tag);if(cls)el.className=cls;if(text!==undefined)el.textContent=text;return el;
  }
  function guideLink(url,label){
    if(!/^https?:\/\//i.test(url))return null;
    const a=guideElement('a','',label);a.href=url;a.target='_blank';a.rel='noopener noreferrer';return a;
  }
  function speakJapanese(text,status){
    if(!('speechSynthesis' in window)||!('SpeechSynthesisUtterance' in window)){status.textContent='Audio is unavailable. Show the Japanese text instead.';return;}
    try{
      const synth=window.speechSynthesis;synth.cancel();
      const words=text.replace(/DADI USA/g,'ダディ・ユーエスエー');
      const utterance=new window.SpeechSynthesisUtterance(words);utterance.lang='ja-JP';utterance.rate=.88;
      const japanese=synth.getVoices().filter(v=>/^ja(?:-|$)/i.test(v.lang));const voice=japanese.find(v=>v.localService)||japanese[0];if(voice)utterance.voice=voice;
      activeSpeech=utterance;status.textContent='Starting Japanese audio…';
      utterance.onstart=()=>{status.textContent='Playing Japanese audio…';};
      utterance.onend=()=>{status.textContent='';if(activeSpeech===utterance)activeSpeech=null;};
      utterance.onerror=()=>{status.textContent='Audio unavailable. Show the Japanese text instead.';if(activeSpeech===utterance)activeSpeech=null;};
      synth.speak(utterance);
    }catch(_){status.textContent='Audio unavailable. Show the Japanese text instead.';}
  }
  function openTravelGuide(kind,heading,entries){
    const old=document.getElementById('travel-guide-dialog');if(old){if(old.open)old.close();old.remove();}
    const dialog=guideElement('dialog','travel-guide-dialog');dialog.id='travel-guide-dialog';dialog.setAttribute('aria-labelledby','travel-guide-heading');
    const header=guideElement('div','travel-guide-header'),title=guideElement('h2','',heading);title.id='travel-guide-heading';header.appendChild(title);
    const close=guideElement('button','','Close');close.type='button';close.addEventListener('click',()=>dialog.close());header.appendChild(close);dialog.appendChild(header);
    const body=guideElement('div','travel-guide-body');
    if(kind==='Phrase')body.appendChild(guideElement('p','travel-guide-caption','Tap Speak to use your device’s Japanese voice, or show the Japanese text directly. Check audio before you go offline.'));
    else{
      const doc=entries.find(x=>/^https?:\/\//i.test(x.doc))?.doc;
      if(doc){const a=guideLink(doc,'Open full Family Field Companion');if(a)body.appendChild(a);}
    }
    let lastPhraseDate=null;
    for(const x of entries){
      if(kind==='Phrase'&&heading==='Japanese phrasebook'&&x.date!==lastPhraseDate){lastPhraseDate=x.date;const label=x.date?new Date(x.date+'T12:00:00').toLocaleDateString('en-US',{month:'short',day:'numeric'}):'Everyday essentials';body.appendChild(guideElement('div','travel-guide-label',label));}
      const section=guideElement('section','travel-guide-entry');section.appendChild(guideElement('h3','',x.title));
      if(kind==='Phrase'){
        section.appendChild(guideElement('p','',x.read));const jp=guideElement('p','travel-guide-japanese',x.details);jp.lang='ja';section.appendChild(jp);
        const status=guideElement('div','','');status.setAttribute('role','status');
        const speak=guideElement('button','','🔊 Speak Japanese');speak.type='button';speak.addEventListener('click',()=>speakJapanese(x.details,status));section.appendChild(speak);section.appendChild(status);
      }else{
        section.appendChild(guideElement('div','travel-guide-label','READ ALOUD'));section.appendChild(guideElement('p','travel-guide-read',x.read));
        const details=guideElement('details');details.appendChild(guideElement('summary','','More background'));details.appendChild(guideElement('p','travel-guide-details',x.details));section.appendChild(details);
        if(x.sources.length){const links=guideElement('div','travel-guide-sources');links.appendChild(guideElement('strong','','Sources'));for(const [label,url] of x.sources){const a=guideLink(url,label);if(a)links.appendChild(a);}section.appendChild(links);}
      }
      body.appendChild(section);
    }
    dialog.appendChild(body);document.body.appendChild(dialog);
    const previous=document.activeElement;dialog.addEventListener('close',()=>{if('speechSynthesis' in window)window.speechSynthesis.cancel();activeSpeech=null;dialog.remove();if(previous?.isConnected)previous.focus();});
    dialog.showModal();
  }
  function addTravelGuideTools(parent,tag,date,item){
    const id=item?.id,heading=item?.title||date;
    const backgrounds=guideEntries(tag,date,'Background',id);
    const phrases=guideEntries(tag,date,'Phrase',id);
    if(!backgrounds.length&&!phrases.length)return;
    const tools=guideElement('div','travel-guide-tools');
    if(backgrounds.length){const b=guideElement('button','','📖 Background'+(backgrounds.length>1?' ('+backgrounds.length+')':''));b.type='button';b.addEventListener('click',()=>openTravelGuide('Background',heading,backgrounds));tools.appendChild(b);}
    if(phrases.length){const b=guideElement('button','','🔊 Japanese');b.type='button';b.addEventListener('click',()=>openTravelGuide('Phrase',item?heading:'Japanese phrases · '+date,phrases));tools.appendChild(b);}
    parent.appendChild(tools);
  }

  function travelNowInZone(tz){
    try{const parts=new Intl.DateTimeFormat('en-CA',{timeZone:tz,year:'numeric',month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit',hourCycle:'h23'}).formatToParts(new Date());const v={};parts.forEach(p=>v[p.type]=p.value);return `${v.year}-${v.month}-${v.day}T${v.hour}:${v.minute}`;}catch(_){return new Date().toISOString().slice(0,16);}
  }
  function travelClass(item){
    if(item.status==='Done'||item.status==='Skipped')return 'done';
    if(item.status==='In Progress')return 'progress';
    const now=travelNowInZone(item.tz),start=`${item.date}T${item.start||'23:59'}`,end=`${item.date}T${item.end||item.start||'23:59'}`,startBy=`${item.date}T${item.startBy||item.start||'23:59'}`;
    if(now>=startBy&&now<=end)return 'warning';
    if(now>end)return 'warning';
    return '';
  }
  async function travelStatus(item,status){
    const previous=item.status;
    if(previous===status)return;
    item.status=status;queueTravel(item,status,previous);localStorage.setItem(TRAVEL_CACHE_KEY,JSON.stringify(travelItems));render();
    if(!accessToken||!navigator.onLine){setStatus('Saved offline on this device; will sync when connected.');return;}
    await flushTravelQueue();
  }
  function travelTripDates(all){return [...new Set(all.filter(x=>x.tag===travelTag).map(x=>x.date))].sort();}
  function tripToday(all){
    const first=all.find(x=>x.tag===travelTag),now=travelNowInZone(first?.tz||'Asia/Tokyo').slice(0,10);
    const dates=travelTripDates(all);
    return dates.includes(now)?now:(dates.find(d=>d>=now)||dates[dates.length-1]||now);
  }
  function scrollToTravelDate(date){
    const target=document.getElementById('travel-day-'+date);
    if(target)target.scrollIntoView({behavior:'auto',block:'start'});
  }
  function setTravelDate(date){
    travelDate=date;
    saveView();
    // Keep the complete itinerary in the DOM; selecting a date only moves the viewport.
    scrollToTravelDate(date);
  }
  function travelStep(dateDirection){
    const all=travelItems.length?travelItems:travelCache(),dates=travelTripDates(all);
    if(!dates.length)return;
    const here=dates.indexOf(travelDate);
    let target;
    if(dateDirection<0)target=here>=0?dates[Math.max(0,here-1)]:[...dates].reverse().find(d=>d<travelDate);
    else target=here>=0?dates[Math.min(dates.length-1,here+1)]:dates.find(d=>d>travelDate);
    if(target)setTravelDate(target);
  }
  function jumpToNextTravelStep(){
    const all=travelItems.length?travelItems:travelCache();
    const ordered=all.filter(x=>x.tag===travelTag&&x.status!=='Done'&&x.status!=='Skipped')
      .sort((a,b)=>a.date.localeCompare(b.date)||(a.start||'99:99').localeCompare(b.start||'99:99')||a.order-b.order);
    const active=ordered.find(x=>x.status==='In Progress');
    const now=ordered.length?travelNowInZone(ordered[0].tz):'';
    const next=active||ordered.find(x=>`${x.date}T${x.startBy||x.start||'23:59'}`>=now)||ordered[0];
    if(!next){setStatus('All travel steps are completed or skipped.');return;}
    travelDate=next.date;saveView();
    const el=document.getElementById('travel-step-'+next.id);
    if(el){el.scrollIntoView({behavior:'smooth',block:'center'});el.classList.add('travel-jump-focus');setTimeout(()=>el.classList.remove('travel-jump-focus'),1800);}
  }
  function refreshTravelRelativeTimes(){
    if(activeTab!=='travel')return;
    const byId=new Map((travelItems.length?travelItems:travelCache()).map(x=>[x.id,x]));
    document.querySelectorAll('.travel-relative[data-travel-id]').forEach(el=>{
      const item=byId.get(el.dataset.travelId);if(!item)return;
      const rel=relativeTravelTime(item);
      el.textContent=rel+(item.startBy&&item.startBy!==item.start?' · Start by '+item.startBy:'')+' · '+item.category;
      el.classList.toggle('urgent',rel.includes('overdue')||rel==='Now');
    });
  }
  function renderTravel(){
    const container=document.getElementById('tasks');container.innerHTML='';
    const all=travelItems.length?travelItems:travelCache();
    const tags=[...new Set(all.map(x=>x.tag).filter(Boolean))].sort();
    const activeTags=tags.filter(t=>tripStatus(t)!=='Archived');
    const visibleTags=tripStatus(travelTag)==='Archived'?[...activeTags,travelTag]:activeTags;
    if(visibleTags.length&&!visibleTags.includes(travelTag))travelTag=visibleTags[0];
    if(!visibleTags.length)travelTag='';
    const picker=document.getElementById('travel-tag');picker.innerHTML='';
    for(const tag of visibleTags){const op=document.createElement('option');op.value=tag;op.textContent=tag+(tripStatus(tag)==='Archived'?' (archived)':'');picker.appendChild(op);}const archiveOption=document.createElement('option');archiveOption.value='__archives__';archiveOption.textContent=`Archived trips (${travelLists.filter(x=>x.status==='Archived').length})…`;picker.appendChild(archiveOption);picker.value=travelTag;
    renderArchiveBrowser();
    renderMasterPhrases(travelTag);
    const archiveAction=document.getElementById('travel-archive-action');archiveAction.style.display=travelTag?'':'none';archiveAction.textContent=tripStatus(travelTag)==='Archived'?'Restore trip':'Archive trip';
    document.getElementById('travel-show-completed').checked=travelShowCompleted;
    document.getElementById('travel-day-controls').style.display='flex';
    const dates=travelTripDates(all);
    if(dates.length&&(!travelDate||!dates.includes(travelDate)))travelDate=tripToday(all);
    const dayPicker=document.getElementById('travel-day-date');
    dayPicker.value=travelDate;
    if(dates.length){dayPicker.min=dates[0];dayPicker.max=dates[dates.length-1];}
    let list=all.filter(x=>x.tag===travelTag).sort((a,b)=>a.date.localeCompare(b.date)||(a.start||'99:99').localeCompare(b.start||'99:99')||a.order-b.order);
    // One chronological queue, with per-day overview expanders and an optional completed filter.
    if(!list.length){container.insertAdjacentHTML('beforeend','<p class="empty">No steps defined for this list.</p>');return;}
    let lastDay='';
    for(const item of list){
      if(item.date!==lastDay){
        const h=document.createElement('h2');h.className='travel-day';h.id='travel-day-'+item.date;
        h.style.scrollMarginTop='14px';
        h.textContent=new Date(item.date+'T12:00:00').toLocaleDateString('en-US',{weekday:'long',month:'short',day:'numeric',year:'numeric'});
        container.appendChild(h);lastDay=item.date;
        {
          const daily=findDailySummary(travelTag,item.date);
          if(daily){
            const overviewToggle=document.createElement('button');
            overviewToggle.className='travel-overview-toggle';
            overviewToggle.textContent=(travelDailyOpen[travelTag+'|'+item.date]?'▾':'▸')+' Daily Overview';
            overviewToggle.setAttribute('aria-expanded',String(!!travelDailyOpen[travelTag+'|'+item.date]));
            overviewToggle.addEventListener('click',()=>{const key=travelTag+'|'+item.date;travelDailyOpen[key]=!travelDailyOpen[key];saveView();render();scrollToTravelDate(item.date);});
            container.appendChild(overviewToggle);
            const panel=document.createElement('section');panel.className='daily-overview-card';panel.setAttribute('aria-label','Daily travel summary');
            panel.style.display=travelDailyOpen[travelTag+'|'+item.date]?'block':'none';
            const eyebrow=document.createElement('div');eyebrow.className='daily-overview-eyebrow';eyebrow.textContent='The day ahead';panel.appendChild(eyebrow);
            const heading=document.createElement('h3');heading.className='daily-overview-title';heading.textContent=daily.title;panel.appendChild(heading);
            const narrative=document.createElement('p');narrative.className='daily-overview-text';narrative.textContent=daily.overview;panel.appendChild(narrative);
            if(daily.watchouts){const watch=document.createElement('div');watch.className='daily-overview-watch';
              const label=document.createElement('strong');label.textContent='Keep in mind: ';watch.appendChild(label);
              watch.appendChild(document.createTextNode(daily.watchouts));panel.appendChild(watch);}
            container.appendChild(panel);
          }
          const dayList=list.filter(x=>x.date===item.date);
          if(dayGuideVisible(dayList,travelShowCompleted))addTravelGuideTools(container,travelTag,item.date);
          const done=dayList.filter(x=>x.status==='Done').length,skipped=dayList.filter(x=>x.status==='Skipped').length;
          const summary=document.createElement('div');summary.className='travel-summary';
          summary.textContent=`${dayList.length} planned · ${done} marked done · ${skipped} skipped · ${Math.max(0,dayList.length-done-skipped)} open`;
          container.appendChild(summary);
        }
      }
      if(!travelShowCompleted&&(item.status==='Done'||item.status==='Skipped'))continue;
      const state=travelClass(item),card=document.createElement('div');card.id='travel-step-'+item.id;card.className=`travel-card ${state} ${item.status==='Skipped'?'skipped':''}`;
      const cb=document.createElement('input');cb.type='checkbox';cb.checked=item.status==='Done';cb.setAttribute('aria-label','Mark '+item.title+' complete');cb.addEventListener('change',()=>travelStatus(item,cb.checked?'Done':'Upcoming'));card.appendChild(cb);
      const content=document.createElement('div');content.style.flex='1 1 0%';content.style.minWidth='0';
      const time=document.createElement('div');time.className='travel-when';time.textContent=formatTravelDateTime(item);content.appendChild(time);
      const relative=document.createElement('div');relative.className='travel-relative';relative.dataset.travelId=item.id;relative.textContent=relativeTravelTime(item)+(item.startBy&&item.startBy!==item.start?' · Start by '+item.startBy:'')+' · '+item.category;
      if(relative.textContent.includes('overdue')||relative.textContent==='Now')relative.classList.add('urgent');content.appendChild(relative);
      const title=document.createElement('div');title.className='travel-title';
      const activityIcon=document.createElement('span');activityIcon.className='travel-activity-icon';activityIcon.textContent=travelActivityIcon(item);activityIcon.setAttribute('aria-hidden','true');title.appendChild(activityIcon);
      const activityName=document.createElement('span');activityName.className='travel-activity-name';activityName.textContent=item.title;title.appendChild(activityName);content.appendChild(title);
      if(state==='progress'||state==='warning'){const st=document.createElement('div');st.className='travel-state';st.textContent=state==='progress'?'IN PROGRESS':'ACTION NEEDED — CHECK TIMING';content.appendChild(st);}
      if(item.status==='Done'||item.status==='Skipped'){
        const outcome=document.createElement('div');outcome.className='travel-outcome';outcome.textContent=item.status==='Skipped'?'Skipped — not done':'Marked done';
        if(item.statusAt)outcome.textContent+=' · '+new Date(item.statusAt).toLocaleString();content.appendChild(outcome);
      }
      const detail=document.createElement('div');detail.className='travel-detail';detail.textContent=item.details;content.appendChild(detail);
      const addLink=(url,text)=>{if(url&&/^https:\/\//.test(url)){const a=document.createElement('a');a.href=url;a.target='_blank';a.rel='noopener noreferrer';a.className='travel-link';a.textContent=text;a.style.marginRight='14px';content.appendChild(a);}};
      addLink(item.mapLink,'Open Google Maps');addLink(item.link,'Ticket / confirmation');
      addTravelGuideTools(content,item.tag,item.date,item);
      const actions=document.createElement('div');actions.className='travel-action-row';
      const button=(text,status,cls='')=>{const b=document.createElement('button');b.textContent=text;b.className=cls;b.addEventListener('click',()=>travelStatus(item,status));actions.appendChild(b);};
      if(item.status==='Skipped')button('Restore to plan','Upcoming');
      else if(item.status==='Done')button('Undo completion','Upcoming');
      else {button(item.status==='In Progress'?'Stop progress':'Mark in progress',item.status==='In Progress'?'Upcoming':'In Progress');button('Skip — not doing','Skipped','skip');}
      content.appendChild(actions);
      card.appendChild(content);container.appendChild(card);
    }
  }


  function initAuth(){
    if(!CLIENT_ID || CLIENT_ID.includes('REPLACE_')){ setStatus('OAuth client ID is not configured.'); return; }
    tokenClient=google.accounts.oauth2.initTokenClient({client_id:CLIENT_ID,scope:SCOPES,callback:(resp)=>{if(resp.error){setStatus('Sign-in failed: '+resp.error);return;}accessToken=resp.access_token;saveToken(accessToken,resp.expires_in);setStatus('Connected.');document.getElementById('connect-btn').style.display='none';Promise.all([fetchTaxonomy(),fetchBoard(),fetchRecurringCompletions(),fetchTravelSummaries(),fetchTravelBackground(),fetchTravelLists(),flushTravelQueue().then(fetchTravel)]).then(fetchTasks);}});
    const cached=loadValidToken();
    if(cached){accessToken=cached;document.getElementById('connect-btn').style.display='none';setStatus('Connected (cached).');if(navigator.onLine)Promise.all([fetchTaxonomy(),fetchBoard(),fetchRecurringCompletions(),fetchTravelSummaries(),fetchTravelBackground(),fetchTravelLists(),flushTravelQueue().then(fetchTravel)]).then(fetchTasks);}else{const c=loadTaxonomyCache();taxonomy=c.labels||{};taxonomyParent=c.parents||{};}
  }
  function connect(){ if(tokenClient) tokenClient.requestAccessToken({prompt:''}); }

  async function fetchTaxonomy(){
    if(!accessToken||!navigator.onLine){const c=loadTaxonomyCache();taxonomy=c.labels||{};taxonomyParent=c.parents||{};return;}
    try{const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${TAXONOMY_SHEET_ID}/values/${TAXONOMY_RANGE}`,{headers:{Authorization:`Bearer ${accessToken}`}});if(!res.ok)throw new Error('HTTP '+res.status);const data=await res.json();const map={},parents={};(data.values||[]).slice(1).forEach(r=>{if(!r[0])return;const code=r[0].trim();map[code]=r[1]||code;parents[code]=(r[2]||'').trim();});taxonomy=map;taxonomyParent=parents;saveTaxonomyCache({labels:map,parents});}catch(e){const c=loadTaxonomyCache();taxonomy=c.labels||{};taxonomyParent=c.parents||{};}
  }
  function getCategoryLabel(tag){if(!tag)return'Uncategorized';const primary=tag.split(/[·/]/).map(t=>t.trim()).find(t=>/^[WP]/.test(t))||tag.trim();let current=primary,guard=0;while(taxonomyParent[current]&&taxonomyParent[current]!=='W'&&taxonomyParent[current]!=='P'&&guard<10){current=taxonomyParent[current];guard++;}return taxonomy[current]||current;}
  function labelTag(tag){if(!tag)return'';return tag.split(/[·/]/).map(part=>{const code=part.trim();return taxonomy[code]?`${code} (${taxonomy[code]})`:code;}).join(' · ');}

  async function fetchBoard(){
    if(!BOARD_SHEET_ID||!accessToken||!navigator.onLine)return;
    try{const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${BOARD_SHEET_ID}/values/${BOARD_RANGE}`,{headers:{Authorization:`Bearer ${accessToken}`}});if(!res.ok)throw new Error('HTTP '+res.status);const data=await res.json();board=(data.values||[]).slice(1).map(r=>({code:r[0]||'',name:r[1]||'',domain:r[2]||'',stage:r[3]||'',priority:r[4]||'Medium',nextUp:r[5]||'',notes:r[6]||'',milestoneDate:r[7]||'',updated:r[8]||'',show:(r[9]||'').toString().toUpperCase()!=='FALSE'})).filter(p=>p.code);localStorage.setItem(BOARD_CACHE_KEY,JSON.stringify(board));}catch(e){const raw=localStorage.getItem(BOARD_CACHE_KEY);board=raw?JSON.parse(raw):[];}
  }

  function loadRecurringCache(){try{return JSON.parse(localStorage.getItem(RECURRING_CACHE_KEY)||'[]');}catch(_){return[];}}
  function saveRecurringCache(){localStorage.setItem(RECURRING_CACHE_KEY,JSON.stringify(recurringCompletions));}
  async function fetchRecurringCompletions(){
    if(!accessToken||!navigator.onLine){recurringCompletions=loadRecurringCache();return;}
    try{
      const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${encodeURIComponent(RECURRING_RANGE)}`,{headers:{Authorization:`Bearer ${accessToken}`}});
      if(!res.ok)throw new Error('HTTP '+res.status);
      const data=await res.json();
      recurringCompletions=(data.values||[]).slice(1).map((r,i)=>({row:i+2,id:r[0]||'',date:r[1]||''})).filter(x=>x.id&&x.date);
      saveRecurringCache();
    }catch(_){recurringCompletions=loadRecurringCache();}
  }

  function localDateStr(d=new Date()){return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;}
  function weekBounds(){const now=new Date();now.setHours(12,0,0,0);const day=(now.getDay()+6)%7;const start=new Date(now);start.setDate(now.getDate()-day);const end=new Date(start);end.setDate(start.getDate()+6);return [localDateStr(start),localDateStr(end)];}
  function recurringQuota(task){const m=String(task.recurrence||'').match(/^([2-7])x\/week$/i);return m?Number(m[1]):null;}
  function recurringCountThisWeek(task){const [start,end]=weekBounds();return recurringCompletions.filter(x=>x.id===task.id&&x.date>=start&&x.date<=end).length;}
  function recurringCompletedToday(task){const today=localDateStr();return recurringCompletions.some(x=>x.id===task.id&&x.date===today);}
  function recurringProgress(task){const q=recurringQuota(task);return q?`${recurringCountThisWeek(task)}/${q}`:'';}
  function recurringVisible(task){
    if(!task.recurrence)return true;
    if(task.done)return false;
    const todayDone=recurringCompletedToday(task);
    const rule=String(task.recurrence).trim();
    if(/^daily$/i.test(rule))return true;
    if(/^weekdays$/i.test(rule)){const d=new Date().getDay();return d>=1&&d<=5;}
    const quota=recurringQuota(task);
    if(quota)return todayDone||recurringCountThisWeek(task)<quota;
    return true;
  }
  async function setRecurringCompletion(task,complete){
    if(!accessToken||!navigator.onLine){setStatus('Connect to Google to update recurring completion.');render();return;}
    const today=localDateStr();
    try{
      if(complete){
        if(recurringCompletedToday(task)){render();return;}
        const appendRange=encodeURIComponent("'Recurring Completions'!A:B");
        const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${appendRange}:append?valueInputOption=RAW&insertDataOption=INSERT_ROWS`,{method:'POST',headers:{Authorization:`Bearer ${accessToken}`,'Content-Type':'application/json'},body:JSON.stringify({values:[[task.id,today]]})});
        if(!res.ok){let detail='HTTP '+res.status;try{const b=await res.json();detail=b?.error?.message||detail;}catch(_){}throw new Error(detail);}
        const data=await res.json();
        const updated=data?.updates?.updatedRange||'';const m=updated.match(/!A(\d+):/);const row=m?Number(m[1]):null;
        recurringCompletions.push({row,id:task.id,date:today});
      }else{
        const hit=recurringCompletions.find(x=>x.id===task.id&&x.date===today);
        if(!hit){render();return;}
        if(!hit.row)await fetchRecurringCompletions();
        const target=recurringCompletions.find(x=>x.id===task.id&&x.date===today);
        if(!target?.row)throw new Error('Could not locate today’s completion row');
        const clearRange=encodeURIComponent(`'Recurring Completions'!A${target.row}:B${target.row}`);
        const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${clearRange}:clear`,{method:'POST',headers:{Authorization:`Bearer ${accessToken}`,'Content-Type':'application/json'},body:'{}'});
        if(!res.ok){let detail='HTTP '+res.status;try{const b=await res.json();detail=b?.error?.message||detail;}catch(_){}throw new Error(detail);}
        recurringCompletions=recurringCompletions.filter(x=>!(x.id===task.id&&x.date===today));
      }
      saveRecurringCache();render();setStatus(complete?'Recurring completion recorded.':'Recurring completion undone.');
    }catch(e){setStatus('Recurring update failed: '+e.message);await fetchRecurringCompletions();render();}
  }

  async function fetchTasks(){
    if(!accessToken||!navigator.onLine)return;setStatus('Syncing…');
    try{const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${TASK_RANGE}`,{headers:{Authorization:`Bearer ${accessToken}`}});if(!res.ok)throw new Error('HTTP '+res.status);const data=await res.json();tasks=(data.values||[]).slice(1).map((r,i)=>({row:i+2,id:r[0]||'',task:r[1]||'',tag:r[2]||'',due:r[3]||'',priority:r[4]||'Medium',notes:r[5]||'',done:(r[6]||'').toString().toUpperCase()==='TRUE',todayFlag:(r[7]||'').toString().trim().toUpperCase(),note:r[8]||'',recurrence:r[9]||''})).filter(t=>t.id);saveCache(tasks);setStatus('Synced '+new Date().toLocaleTimeString());render();flushQueue();}catch(e){setStatus('Sync failed, showing cached data: '+e.message);tasks=loadCache();render();}
  }

  async function writeColumn(task,column,field,value){task[field]=value;saveCache(tasks);render();const cellValue=typeof value==='boolean'?(value?'TRUE':'FALSE'):value;if(accessToken&&navigator.onLine){try{const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${column}${task.row}?valueInputOption=RAW`,{method:'PUT',headers:{Authorization:`Bearer ${accessToken}`,'Content-Type':'application/json'},body:JSON.stringify({values:[[cellValue]]})});if(!res.ok)throw new Error('HTTP '+res.status);setStatus('Saved.');}catch(e){queueWrite(task.row,column,cellValue);setStatus('Offline or write failed — queued for later sync.');}}else{queueWrite(task.row,column,cellValue);setStatus('Offline — change queued, will sync when connected.');}}
  const toggleDone=(task,v)=>task.recurrence?setRecurringCompletion(task,v):writeColumn(task,'G','done',v);
  const toggleTodayShared=(task,v)=>writeColumn(task,'H','todayFlag',v?'TRUE':'FALSE');
  function todayStr(){return localDateStr();}
  async function saveTaskNotes(task,text){
    const button=document.getElementById('task-notes-save');
    const original=button.textContent;
    const value=text||'';
    button.disabled=true;
    button.textContent='Saving…';
    try{
      if(!accessToken||!navigator.onLine)throw new Error('Not connected to Google');
      const range=`F${task.row}`;
      const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${encodeURIComponent(range)}?valueInputOption=RAW`,{method:'PUT',headers:{Authorization:`Bearer ${accessToken}`,'Content-Type':'application/json'},body:JSON.stringify({values:[[value]]})});
      if(!res.ok){let detail='HTTP '+res.status;try{const body=await res.json();detail=body?.error?.message||detail;}catch(_){}throw new Error(detail);}
      task.notes=value;
      saveCache(tasks);
      render();
      setStatus('Notes saved.');
      button.textContent='Saved';
      setTimeout(()=>{if(detailTask===task){button.disabled=false;button.textContent='Save notes';}},900);
      return true;
    }catch(e){
      setStatus('Notes save failed: '+e.message);
      button.disabled=false;
      button.textContent='Try again';
      return false;
    }
  }

  async function flushQueue(){const q=getQueue();if(!q.length||!accessToken||!navigator.onLine)return;setStatus(`Syncing ${q.length} queued change(s)…`);for(const item of q){try{const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${item.column}${item.row}?valueInputOption=RAW`,{method:'PUT',headers:{Authorization:`Bearer ${accessToken}`,'Content-Type':'application/json'},body:JSON.stringify({values:[[item.value]]})});if(!res.ok)throw new Error('HTTP '+res.status);}catch(e){setStatus('Some queued changes failed to sync — will retry next time.');return;}}clearQueue();setStatus('All queued changes synced.');}

  function normalizeDue(due){if(!due)return'';if(/^\d{4}-\d{2}-\d{2}$/.test(due))return due;const m=due.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);return m?`${m[3]}-${m[1].padStart(2,'0')}-${m[2].padStart(2,'0')}`:'';}
  function isOverdue(t){if(t.recurrence)return false;const norm=normalizeDue(t.due);return !t.done&&!!norm&&norm<todayStr();}
  function isToday(t){if(t.todayFlag==='FALSE')return false;if(t.todayFlag==='TRUE')return true;return CFG.dueDateImpliesToday ? normalizeDue(t.due)===todayStr() : false;}

  function openTaskModal(task){detailTask=task;document.getElementById('task-modal-title').textContent=task.task;document.getElementById('task-modal-meta').textContent=[labelTag(task.tag),task.priority,task.due?`Due ${task.due}`:'',task.recurrence?`Recurring ${task.recurrence}`:''].filter(Boolean).join(' · ');document.getElementById('task-modal-notes').value=task.notes||'';document.getElementById('task-modal').style.display='flex';}
  function closeTaskModal(){document.getElementById('task-modal').style.display='none';detailTask=null;}

  function render(){if(activeTab==='travel'){renderTravel();return;}if(activeTab==='board'){renderBoard();return;}const base=tasks.length?tasks:loadCache();const list=base.filter(recurringVisible);const container=document.getElementById('tasks');container.innerHTML='';const todayItems=list.filter(isToday),workItems=list.filter(t=>t.tag.trim().startsWith('W')&&!isToday(t)),personalItems=list.filter(t=>t.tag.trim().startsWith('P')&&!isToday(t)),otherItems=list.filter(t=>!t.tag.trim().startsWith('W')&&!t.tag.trim().startsWith('P')&&!isToday(t));
    function taskRow(t){const recurringDone=t.recurrence&&recurringCompletedToday(t);const checked=t.recurrence?recurringDone:t.done;const progress=t.recurrence?recurringProgress(t):'';const row=document.createElement('div');row.className='item'+(checked?' done':'');row.innerHTML=`<input type="checkbox" ${checked?'checked':''}/><div class="content"><div class="label">${escapeHtml(t.task)}${t.notes?' <span class="note-flag" title="Has notes">📝</span>':''}</div><div class="proj">${escapeHtml(labelTag(t.tag))} · <span class="priority-tag">${escapeHtml(t.priority||'Medium')}</span>${progress?` · <span class="recurring-progress">${escapeHtml(progress)}</span>`:''}</div></div><div class="due-col${(!t.recurrence&&isOverdue(t))?' overdue':''}">${escapeHtml(t.recurrence?'':(t.due||''))}</div><button type="button" class="today-btn ${isToday(t)?'active':''}" aria-label="Toggle Today"></button>`;
      row.querySelector('input').addEventListener('click',e=>e.stopPropagation());row.querySelector('input').addEventListener('change',e=>toggleDone(t,e.target.checked));row.querySelector('.today-btn').addEventListener('click',e=>{e.preventDefault();e.stopPropagation();toggleTodayShared(t,!isToday(t));});row.querySelector('.content').addEventListener('click',e=>{e.preventDefault();e.stopPropagation();openTaskModal(t);});row.addEventListener('click',()=>openTaskModal(t));return row;}
    const subhead=t=>{const h=document.createElement('div');h.className='subhead';h.textContent=t;return h;};const domainHead=t=>{const h=document.createElement('div');h.className='group-head';h.textContent=t;return h;};
    const byDate=items=>[...items].sort((a,b)=>{if(a.done!==b.done)return a.done?1:-1;const da=normalizeDue(a.due),db=normalizeDue(b.due);if(!da&&!db)return 0;if(!da)return 1;if(!db)return-1;return da.localeCompare(db);});const byPriority=items=>{const order={High:0,Medium:1,Low:2};return [...items].sort((a,b)=>{if(a.done!==b.done)return a.done?1:-1;const p=(order[a.priority]??1)-(order[b.priority]??1);if(p)return p;const da=normalizeDue(a.due),db=normalizeDue(b.due);if(!da&&!db)return 0;if(!da)return 1;if(!db)return-1;return da.localeCompare(db);});};
    function renderGrouped(items){if(sortMode==='category'){const groups={};items.forEach(t=>(groups[getCategoryLabel(t.tag)]??=[]).push(t));Object.keys(groups).sort().forEach(cat=>{container.appendChild(subhead(cat));byPriority(groups[cat]).forEach(t=>container.appendChild(taskRow(t)));});}else{['High','Medium','Low'].forEach(tier=>{const x=items.filter(t=>(t.priority||'Medium')===tier);if(x.length){container.appendChild(subhead(tier));byDate(x).forEach(t=>container.appendChild(taskRow(t)));}});}}
    function section(title,items){if(!items.length)return;container.appendChild(domainHead(title));renderGrouped(items);}
    function todaySection(items){if(!items.length)return;container.appendChild(domainHead('Today'));const work=items.filter(t=>t.tag.trim().startsWith('W')),personal=items.filter(t=>t.tag.trim().startsWith('P')),other=items.filter(t=>!t.tag.trim().startsWith('W')&&!t.tag.trim().startsWith('P'));const ordered=domainFirst==='Personal'?[['Personal',personal],['Work',work]]:[['Work',work],['Personal',personal]];ordered.forEach(([label,group])=>{if(!group.length)return;container.appendChild(subhead(label));renderGrouped(group);});if(other.length){container.appendChild(subhead('Other'));renderGrouped(other);}}
    todaySection(todayItems);if(domainFirst==='Personal'){section('Personal',personalItems);section('Work',workItems);}else{section('Work',workItems);section('Personal',personalItems);}section('Other',otherItems);if(!list.length)container.innerHTML='<p class="empty">No tasks loaded yet. Connect to sync.</p>';
  }

  function yearProgressPct(dateStr){if(!dateStr)return null;const d=new Date(dateStr+(dateStr.length===10?'T12:00:00':''));if(Number.isNaN(d.getTime()))return null;const start=new Date(d.getFullYear(),0,1),end=new Date(d.getFullYear(),11,31);return Math.round(((d-start)/(end-start))*100);}
  function getTopLevelCodes(root){return Object.keys(taxonomyParent).filter(code=>taxonomyParent[code]===root).sort();}
  function renderBoard(){const container=document.getElementById('tasks');container.innerHTML='';const list=board.length?board:JSON.parse(localStorage.getItem(BOARD_CACHE_KEY)||'[]');function card(p){const el=document.createElement('div');el.className='board-card priority-'+(p.priority||'Medium').toLowerCase()+(p.stage==='Untracked'?' untracked':'');const pct=yearProgressPct(p.milestoneDate),codeLabel=taxonomy[p.code]?' · '+taxonomy[p.code]:'';el.innerHTML=`<div class="board-head"><span class="board-code">${escapeHtml(p.code+codeLabel)}</span><span class="board-stage">${escapeHtml(p.stage)}</span></div><div class="board-name">${escapeHtml(p.name)}</div>${p.nextUp?`<div class="board-next">${escapeHtml(p.nextUp)}</div>`:''}${pct!==null?`<div class="board-track"><div class="board-marker" style="left:${pct}%"></div></div><div class="board-date">${escapeHtml(p.milestoneDate)}</div>`:''}${p.notes?`<div class="board-notes">${escapeHtml(p.notes)}</div>`:''}`;return el;}function section(title,root){let items;if(boardMode==='all'){const tracked={};list.forEach(p=>{if(!tracked[p.code])tracked[p.code]=p;});items=getTopLevelCodes(root).map(code=>tracked[code]||{code,name:taxonomy[code]||code,domain:root,stage:'Untracked',priority:'Low',nextUp:'',notes:'',milestoneDate:'',updated:'',show:true});}else items=list.filter(p=>p.domain===root&&p.show);if(!items.length)return;const h=document.createElement('div');h.className='group-head';h.textContent=title;container.appendChild(h);const order={Milestone:0,Active:1,Scoping:2,Waiting:3,'Wrapping up':4,Monitor:5,'On-hold':6,Untracked:7};items.sort((a,b)=>(order[a.stage]??5)-(order[b.stage]??5)||a.code.localeCompare(b.code,undefined,{numeric:true}));items.forEach(p=>container.appendChild(card(p)));}section('Work','W');section('Personal','P');if(!(boardMode==='all'?(getTopLevelCodes('W').length||getTopLevelCodes('P').length):list.some(p=>p.show)))container.innerHTML='<p class="empty">No board data loaded yet.</p>';}

  function setTab(tab){activeTab=tab;for(const id of ['tasks','board','travel'])document.getElementById('tab-'+id).classList.toggle('active',tab===id);document.getElementById('sort-controls').style.display=tab==='tasks'?'flex':'none';document.getElementById('board-controls').style.display=tab==='board'?'flex':'none';document.getElementById('travel-controls').style.display=tab==='travel'?'flex':'none';saveView();render();}

  function bindEvents(){document.getElementById('connect-btn').addEventListener('click',connect);document.getElementById('tab-tasks').addEventListener('click',()=>setTab('tasks'));document.getElementById('tab-board').addEventListener('click',()=>setTab('board'));document.getElementById('tab-travel').addEventListener('click',()=>setTab('travel'));document.getElementById('travel-tag').addEventListener('change',e=>{if(e.target.value==='__archives__'){travelArchiveBrowser=true;renderArchiveBrowser();e.target.value=travelTag;return;}travelTag=e.target.value;travelArchiveBrowser=false;travelDate='';saveView();render();});document.getElementById('travel-view-next').addEventListener('click',jumpToNextTravelStep);document.getElementById('travel-archive-action').addEventListener('click',()=>changeTripStatus(travelTag,tripStatus(travelTag)==='Archived'?'Active':'Archived'));document.getElementById('travel-show-completed').addEventListener('change',e=>{travelShowCompleted=e.target.checked;saveView();render();});document.getElementById('travel-day-date').addEventListener('change',e=>setTravelDate(e.target.value));document.getElementById('travel-day-prev').addEventListener('click',()=>travelStep(-1));document.getElementById('travel-day-next').addEventListener('click',()=>travelStep(1));document.getElementById('travel-day-today').addEventListener('click',()=>setTravelDate(tripToday(travelItems.length?travelItems:travelCache())));document.getElementById('sort-domain').addEventListener('click',()=>{domainFirst=domainFirst==='Work'?'Personal':'Work';document.getElementById('sort-domain').textContent=domainFirst+' first';saveView();render();});['category','priority'].forEach(mode=>document.getElementById('sort-'+mode).addEventListener('click',()=>{sortMode=mode;['category','priority'].forEach(m=>document.getElementById('sort-'+m).classList.toggle('active',m===mode));saveView();render();}));['tracked','all'].forEach(mode=>document.getElementById('board-'+mode).addEventListener('click',()=>{boardMode=mode;['tracked','all'].forEach(m=>document.getElementById('board-'+m).classList.toggle('active',m===mode));saveView();render();}));document.getElementById('task-modal-close').addEventListener('click',closeTaskModal);document.getElementById('task-modal').addEventListener('click',e=>{if(e.target.id==='task-modal')closeTaskModal();});document.getElementById('task-notes-save').addEventListener('click',async()=>{const task=detailTask;if(!task)return;const text=document.getElementById('task-modal-notes').value;const ok=await saveTaskNotes(task,text);if(ok&&detailTask===task)document.getElementById('task-modal-notes').value=task.notes||'';});}

  function boot(){injectShell();if(new Date().getDay()===0||new Date().getDay()===6)domainFirst='Personal';restoreView();document.getElementById('sort-domain').textContent=domainFirst+' first';['category','priority'].forEach(m=>document.getElementById('sort-'+m).classList.toggle('active',m===sortMode));['tracked','all'].forEach(m=>document.getElementById('board-'+m).classList.toggle('active',m===boardMode));for(const id of ['tasks','board','travel'])document.getElementById('tab-'+id).classList.toggle('active',activeTab===id);document.getElementById('sort-controls').style.display=activeTab==='tasks'?'flex':'none';document.getElementById('board-controls').style.display=activeTab==='board'?'flex':'none';document.getElementById('travel-controls').style.display=activeTab==='travel'?'flex':'none';travelItems=travelCache();travelLists=listsCache();travelSummaries=travelSummariesCache();travelBackground=backgroundCache();tasks=loadCache();const c=loadTaxonomyCache();taxonomy=c.labels||{};taxonomyParent=c.parents||{};board=JSON.parse(localStorage.getItem(BOARD_CACHE_KEY)||'[]');render();bindEvents();if(typeof google==='undefined'||!google.accounts?.oauth2)setStatus('Google sign-in library did not load. Refresh when online.');else initAuth();}

  window.addEventListener('online',()=>{setStatus('Back online, syncing…');if(accessToken)Promise.all([fetchTaxonomy(),fetchBoard(),fetchRecurringCompletions(),fetchTravelSummaries(),fetchTravelBackground(),fetchTravelLists(),flushTravelQueue().then(fetchTravel)]).then(fetchTasks);});window.addEventListener('offline',()=>setStatus('Offline — showing cached data.'));
  if('serviceWorker'in navigator)window.addEventListener('load',()=>navigator.serviceWorker.register('./service-worker.js'));
  window.addEventListener('load',boot);
  setInterval(refreshTravelRelativeTimes,60000);
})();

