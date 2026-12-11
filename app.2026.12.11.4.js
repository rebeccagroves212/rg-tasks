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

  let activeTab = 'today';
  const sortByView = {today:'priority', tasks:'project'};
  let sortMode = sortByView.today;
  let boardMode = 'tracked';
  let showCompleted = false;
  let tokenClient = null;
  let accessToken = null;
  let tasks = [];
  let taxonomy = {};
  let taxonomyParent = {};
  let board = [];
  let recurringCompletions = [];
  let detailTask = null;
  let addingTask = false;
  let pendingTask = null;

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
        .tab-bar{display:flex;gap:6px;margin-bottom:.75rem}.tab-bar button{font-size:13px;padding:6px 14px;border:1px solid #d0cfc8;border-radius:20px;background:#fff;cursor:pointer;color:#555;font-family:inherit}.tab-bar button.active{background:#1a1a18;color:#fff;border-color:#1a1a18}
        #sort-controls,#board-controls{display:flex;gap:6px;margin-bottom:1rem;flex-wrap:wrap}#sort-controls button,#board-controls button{font-size:12px;padding:5px 12px;border:1px solid #d0cfc8;border-radius:16px;background:#f0f0ee;cursor:pointer;color:#666;font-family:inherit}#sort-controls button.active,#board-controls button.active{background:var(--app-accent);color:#fff;border-color:var(--app-accent)}
        .group-head{font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.08em;color:#888;margin:1.2rem 0 .4rem;padding-bottom:4px;border-bottom:1.5px solid #d0cfc8}.subhead{font-size:12px;font-weight:600;color:#666;margin:.6rem 0 .15rem 4px}
        .item{display:flex;align-items:flex-start;gap:10px;padding:10px 4px;border-bottom:.5px solid #e8e6df;cursor:pointer}.item input[type=checkbox]{width:18px;height:18px;margin-top:2px;flex-shrink:0;accent-color:var(--app-accent)}.content{flex:1;min-width:0}.label{font-size:14px;font-weight:500}.item.done .label{color:#aaa;text-decoration:line-through}.proj{font-size:11.5px;color:#999;margin-top:2px}.priority-tag{font-weight:600}.due-col{margin-left:auto;font-size:11.5px;color:#999;white-space:nowrap;padding-top:2px;flex-shrink:0}.due-col.overdue{color:#d32f2f;font-weight:700}.today-btn{width:16px;height:16px;border-radius:50%;border:1.5px solid #ccc;margin-top:2px;flex-shrink:0;cursor:pointer;background:transparent}.today-btn.active{background:var(--app-accent);border-color:var(--app-accent)}.note-flag{font-size:12px;margin-left:2px}.empty{font-size:13px;color:#999;padding:2rem 0;text-align:center}
        .board-card{border:1px solid #e0dfd8;border-radius:8px;padding:10px 12px;margin-bottom:8px;border-left:3px solid #ccc}.board-card.priority-high{border-left-color:#c0392b}.board-card.priority-medium{border-left-color:#e67e22}.board-card.priority-low{border-left-color:#ccc}.board-card.untracked{opacity:.6;border-left-color:#ddd}.board-head{display:flex;justify-content:space-between;align-items:center;margin-bottom:3px}.board-code{font-size:10.5px;color:#999}.board-stage{font-size:9px;font-weight:700;text-transform:uppercase;color:#888;background:#f0f0ee;padding:2px 6px;border-radius:3px}.board-name{font-size:14px;font-weight:600;margin-bottom:3px}.board-next{font-size:12.5px;color:#444;margin-bottom:4px}.board-track{position:relative;height:4px;background:#eee;border-radius:2px;margin:6px 0 2px}.board-marker{position:absolute;top:-3px;width:10px;height:10px;border-radius:50%;background:var(--app-accent);transform:translateX(-50%)}.board-date{font-size:10.5px;color:#999;margin-bottom:4px}.board-notes{font-size:11.5px;color:#888;line-height:1.4}
        #task-modal{display:none;position:fixed;inset:0;background:rgba(0,0,0,.4);align-items:flex-end;justify-content:center;z-index:50}.modal-box{background:#fff;width:100%;max-width:640px;border-radius:14px 14px 0 0;padding:1rem 1rem 1.25rem;max-height:82%;overflow-y:auto}.modal-title{font-size:16px;font-weight:650;margin-bottom:8px}.detail-meta{font-size:12px;color:#777;margin-bottom:10px}.detail-section{margin-top:10px}.detail-label{font-size:10px;text-transform:uppercase;letter-spacing:.06em;color:#999;font-weight:700;margin-bottom:4px}.detail-text{font-size:13.5px;line-height:1.45;white-space:pre-wrap;background:#f5f4f0;border-radius:8px;padding:9px 10px}.detail-empty{color:#aaa;font-style:italic}.detail-actions{display:flex;justify-content:flex-end;gap:8px;margin-top:12px;flex-wrap:wrap}.detail-actions button{font-size:14px;padding:8px 14px;border-radius:8px;border:none;cursor:pointer;font-family:inherit}.secondary{background:#f0f0ee;color:#555}.primary{background:var(--app-accent);color:#fff;font-weight:500}#task-modal-notes{width:100%;font-family:inherit;font-size:14px;border:1px solid #d0cfc8;border-radius:8px;padding:10px;resize:vertical;min-height:110px;background:#fff;color:inherit}#task-modal-name,#task-modal-priority{width:100%;font-family:inherit;font-size:14px;border:1px solid #d0cfc8;border-radius:8px;padding:10px;background:#fff;color:inherit}#task-modal-name:focus-visible,#task-modal-priority:focus-visible{outline:2px solid var(--app-accent);outline-offset:2px}
        #task-modal-category,#task-modal-due{width:100%;font:inherit;font-size:14px;border:1px solid #d0cfc8;border-radius:8px;padding:10px;background:#fff;color:inherit}
        .modal-box{max-height:90vh;max-height:90dvh}.detail-label{display:block}.detail-text{font-size:15px;line-height:1.7;overflow-wrap:anywhere;padding:12px 14px;white-space:normal}.detail-text p{white-space:pre-wrap;margin:0 0 .9em}.detail-text p:last-child{margin-bottom:0}.detail-text a{color:var(--app-accent);text-decoration:underline}.detail-text .note-date{display:block;font-weight:650;font-size:13px;color:#777;margin-bottom:4px}.detail-actions button:disabled{opacity:.55;cursor:default}.detail-fields{display:grid;grid-template-columns:1fr 1fr;gap:8px}.detail-fields .wide{grid-column:1/-1}.modal-heading{display:flex;align-items:flex-start;justify-content:space-between;gap:12px}.modal-heading button{font:inherit;border:0;background:transparent;color:inherit;padding:4px 8px;cursor:pointer}.detail-feedback{font-size:13px;line-height:1.4;margin-top:8px;color:#777;white-space:pre-wrap}.detail-feedback.error{color:#d32f2f}
        @media(prefers-color-scheme:dark){#task-modal-category,#task-modal-due{background:#252523;color:#e8e6df;border-color:#333}.detail-text a{color:#75d5bf}.detail-text .note-date,.detail-feedback{color:#aaa}.detail-feedback.error{color:#ff8a80}}
        @media(prefers-color-scheme:dark){body{background:#1c1c1a;color:#e8e6df}.group-head{color:#888;border-bottom-color:#333}.item{border-bottom-color:#2e2e2b}.label{color:#e8e6df}.item.done .label{color:#666}.proj,.subhead{color:#888}.tab-bar button,#sort-controls button,#board-controls button{background:#252523;border-color:#333;color:#999}.tab-bar button.active{background:#e8e6df;color:#1a1a18;border-color:#e8e6df}.board-card{border-color:#333}.board-stage{background:#252523;color:#999}.board-name{color:#e8e6df}.board-next{color:#ccc}.modal-box{background:#1c1c1a}.detail-text,#task-modal-notes,#task-modal-name,#task-modal-priority{background:#252523;color:#e8e6df;border-color:#333}.secondary{background:#252523;color:#aaa}}
        .tab-bar button,#sort-controls button,#sort-controls select,.view-link{min-height:44px}
        .app-header #add-task{margin-left:auto;min-height:44px;padding:8px 14px;border:0;border-radius:8px;font:inherit;font-size:14px;cursor:pointer}
        #new-task-notes{width:100%;min-height:64px;padding:10px;border:1px solid #d0cfc8;border-radius:8px;font:inherit;font-size:14px;resize:vertical}
        .pin-task{display:flex;align-items:center;gap:8px;min-height:44px;font-size:14px}.pin-task input{accent-color:var(--app-accent)}
        @media(prefers-color-scheme:dark){#new-task-notes{background:#252523;color:inherit;border-color:#333}}
        #sort-controls{align-items:center;column-gap:10px;row-gap:5px}
        #sort-controls label{display:flex;align-items:center;gap:5px;font-size:13px;font-weight:600}
        #sort-controls select,.view-link{font:inherit;font-size:14px;color:#242421;background:#fff;border:1px solid #c9c8c0;border-radius:9px;padding:6px 9px}
        [hidden]{display:none!important} .view-link{cursor:pointer;margin-top:10px}
        .today-head{margin:.75rem 0 .5rem}.today-head h2{font-size:24px;font-weight:650;letter-spacing:-.03em}.today-head p{font-size:13px;color:#62625b;margin-top:3px}
        .project-domain{font-size:20px;margin:1.25rem 0 -.45rem;letter-spacing:-.02em}
        .group-head{color:#5c5c55}.proj,.due-col,.empty{color:#66665f}.label{overflow-wrap:anywhere}
        .item{align-items:flex-start;padding:0 0 0 2px;gap:8px}.item .content{padding:11px 0}.item .label{font-size:15px;line-height:1.32}
        .item .proj{font-size:12px;line-height:1.32;margin-top:4px}
        .item .due-col{padding-top:13px}
        .check-hit,.today-btn{display:grid;place-items:center;width:44px;height:44px;min-width:44px;margin:0;flex:none;cursor:pointer}
        .item input[type=checkbox]{margin:0;width:19px;height:19px}
        .item .today-btn{background:transparent;border:0;border-radius:9px;color:inherit}
        .today-btn::before{content:'';width:13px;height:13px;border:1.5px solid #787871;border-radius:50%}
        .today-btn.active::before{background:var(--app-accent);border-color:var(--app-accent)}
        #status{margin:4px 0 10px;color:#66665f}#version-tag{font-size:10px;margin:0;color:#66665f}
        @media(max-width:400px){body{padding-inline:12px}.item{gap:4px}.item .due-col{font-size:10.5px}#sort-controls{gap:5px}#sort-controls select{padding-inline:5px}}
        @media(prefers-color-scheme:dark){#sort-controls select,.view-link{color:#e8e6df;background:#252523;border-color:#5b5b54}.today-head p,.group-head,.proj,.due-col,.empty,#status,#version-tag{color:#b6b6ac}.due-col.overdue{color:#ff8a80}}
      </style>`);

    document.body.innerHTML = `
      <div class="app-header"><img src="${escapeHtml(CFG.icon || './icon.jpg')}" class="app-image" alt="App"><h1>${escapeHtml(CFG.appName || 'Tasks')}</h1><button class="primary" id="add-task" type="button">+ Add task</button></div>
      <div id="version-tag">App code: ${escapeHtml(APP_VERSION)}</div>
      <div id="status" role="status">Loading…</div><button id="connect-btn">Connect to Google</button>
      <nav class="tab-bar" aria-label="Task views"><button type="button" id="tab-today" class="active" aria-pressed="true">Today</button><button type="button" id="tab-tasks" aria-pressed="false">All tasks</button><button type="button" id="tab-board" aria-pressed="false">Board</button></nav>
      <div id="sort-controls">
        <label>Sort <select id="task-sort"><option value="priority">Priority</option><option value="date">Due date</option><option value="project">Project</option><option value="category">Category</option></select></label>
        <label>Show <select id="task-domain"><option value="all">Work + personal</option><option value="work">Work</option><option value="personal">Personal</option></select></label>
        <button id="show-completed" type="button" aria-pressed="false">Show completed</button>
      </div>
      <div id="board-controls" style="display:none"><button id="board-tracked" class="active">Tracked Only</button><button id="board-all">All Categories</button></div>
      <div id="tasks"></div>
      <div id="task-modal"><div class="modal-box" role="dialog" aria-modal="true" aria-labelledby="task-modal-title">
        <div class="modal-heading"><div class="modal-title" id="task-modal-title"></div><button id="task-modal-close" type="button" aria-label="Close task">✕</button></div>
        <div class="detail-meta" id="task-modal-meta"></div>
        <div id="task-modal-read">
          <div class="detail-section"><div class="detail-label">Notes</div><div class="detail-text" id="task-notes-reader"></div></div>
          <div class="detail-actions"><button id="task-notes-edit" type="button" class="secondary">Edit notes</button><button id="task-details-edit" type="button" class="primary">Edit task</button></div>
        </div>
        <form id="task-modal-edit" hidden>
          <div class="detail-fields">
            <div class="detail-section wide"><label class="detail-label" for="task-modal-name">Task title</label><input type="text" id="task-modal-name" maxlength="500" autocomplete="off"></div>
            <div class="detail-section wide"><label class="detail-label" for="task-modal-category">Category (Work / Personal)</label><select id="task-modal-category"></select></div>
            <div class="detail-section"><label class="detail-label" for="task-modal-priority">Priority</label><select id="task-modal-priority"><option value="">Not set</option><option value="High">High</option><option value="Medium">Medium</option><option value="Low">Low</option></select></div>
            <div class="detail-section"><label class="detail-label" for="task-modal-due">Due date</label><input type="date" id="task-modal-due"></div>
          </div>
          <div id="new-task-fields" hidden>
            <div class="detail-section"><label class="detail-label" for="new-task-notes">Notes</label><textarea id="new-task-notes"></textarea></div>
            <label class="pin-task"><input type="checkbox" id="new-task-today"> Pin to Today</label>
          </div>
          <div class="detail-actions"><button id="task-details-cancel" type="button" class="secondary">Cancel</button><button id="task-details-save" type="submit" class="primary">Save task</button></div>
        </form>
        <div id="task-modal-notes-edit" hidden>
          <div class="detail-section"><label class="detail-label" for="task-modal-notes">Edit notes</label><textarea id="task-modal-notes" placeholder="Add task details…"></textarea></div>
          <div class="detail-actions"><button id="task-notes-cancel" type="button" class="secondary">Cancel</button><button id="task-notes-save" type="button" class="primary">Save notes</button></div>
        </div>
        <div id="task-modal-feedback" class="detail-feedback" role="status" aria-live="polite"></div>
      </div></div>`;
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

  function initAuth(){
    if(!CLIENT_ID || CLIENT_ID.includes('REPLACE_')){ setStatus('OAuth client ID is not configured.'); return; }
    tokenClient=google.accounts.oauth2.initTokenClient({client_id:CLIENT_ID,scope:SCOPES,callback:(resp)=>{if(resp.error){setStatus('Sign-in failed: '+resp.error);return;}accessToken=resp.access_token;saveToken(accessToken,resp.expires_in);setStatus('Connected.');document.getElementById('connect-btn').style.display='none';Promise.all([fetchTaxonomy(),fetchBoard(),fetchRecurringCompletions()]).then(fetchTasks);}});
    const cached=loadValidToken();
    if(cached){accessToken=cached;document.getElementById('connect-btn').style.display='none';setStatus('Connected (cached).');if(navigator.onLine)Promise.all([fetchTaxonomy(),fetchBoard(),fetchRecurringCompletions()]).then(fetchTasks);}else{const c=loadTaxonomyCache();taxonomy=c.labels||{};taxonomyParent=c.parents||{};}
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

  async function readTaskRows(){
    const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${encodeURIComponent(TASK_RANGE)}`,{headers:{Authorization:`Bearer ${accessToken}`}});
    if(res.status===401)expireGoogleSession();
    if(!res.ok)throw new Error('HTTP '+res.status);
    return (await res.json()).values||[];
  }
  function loadTaskRows(rows){
    tasks=rows.slice(1).map((r,i)=>({row:i+2,id:r[0]||'',task:r[1]||'',tag:r[2]||'',due:r[3]||'',priority:r[4]||'Medium',notes:r[5]||'',done:(r[6]||'').toString().toUpperCase()==='TRUE',todayFlag:(r[7]||'').toString().trim().toUpperCase(),note:r[8]||'',recurrence:r[9]||''})).filter(t=>t.id);
    saveCache(tasks);
  }
  async function fetchTasks(){
    if(!accessToken||!navigator.onLine)return;setStatus('Syncing…');
    if(addingTask&&!pendingTask){
      const tag=document.getElementById('task-modal-category').value;
      categoryOptions({tag});
    }
    try{loadTaskRows(await readTaskRows());setStatus('Synced '+new Date().toLocaleTimeString());render();flushQueue();}catch(e){setStatus('Sync failed, showing cached data: '+e.message);tasks=loadCache();render();}
  }

  async function writeColumn(task,column,field,value){task[field]=value;saveCache(tasks);render();const cellValue=typeof value==='boolean'?(value?'TRUE':'FALSE'):value;if(accessToken&&navigator.onLine){try{const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${column}${task.row}?valueInputOption=RAW`,{method:'PUT',headers:{Authorization:`Bearer ${accessToken}`,'Content-Type':'application/json'},body:JSON.stringify({values:[[cellValue]]})});if(!res.ok)throw new Error('HTTP '+res.status);setStatus('Saved.');return 'saved';}catch(e){queueWrite(task.row,column,cellValue);setStatus('Offline or write failed — queued for later sync.');return 'queued';}}else{queueWrite(task.row,column,cellValue);setStatus('Offline — change queued, will sync when connected.');return 'queued';}}
  const toggleDone=(task,v)=>task.recurrence?setRecurringCompletion(task,v):writeColumn(task,'G','done',v);
  const toggleTodayShared=(task,v)=>writeColumn(task,'H','todayFlag',v?'TRUE':'FALSE');
  function todayStr(){return localDateStr();}
  function modalFeedback(message,error=false){
    const el=document.getElementById('task-modal-feedback');
    el.textContent=message;el.classList.toggle('error',error);
  }
  let detailSaving=false;
  function setDetailSaving(value){
    detailSaving=value;
    ['task-modal-close','task-details-cancel','task-notes-cancel','task-details-save','task-notes-save'].forEach(id=>document.getElementById(id).disabled=value);
    if(addingTask){
      document.querySelectorAll('#task-modal-edit input, #task-modal-edit select, #task-modal-edit textarea').forEach(field=>field.disabled=value||Boolean(pendingTask));
      document.getElementById('task-details-save').textContent=pendingTask?'Check save':'Add task';
    }
  }
  async function saveDetailFields(task,changes){
    if(!accessToken||!navigator.onLine)throw new Error('Connect to Google to save these changes. Your edits are still here.');
    const auth={Authorization:`Bearer ${accessToken}`};
    const base=`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values`;
    const cell=column=>`'Tasks'!${column}${task.row}`;
    const read=await fetch(`${base}/${encodeURIComponent(`'Tasks'!A${task.row}:J${task.row}`)}`,{headers:auth});
    if(!read.ok)throw new Error('Could not refresh the task (HTTP '+read.status+').');
    const current=(await read.json()).values?.[0]||[];
    if(current[0]!==task.id)throw new Error('Task list changed. Close this task, refresh the app and reopen it.');
    for(const [column,field] of changes){
      const index=column.charCodeAt(0)-65;
      const before=field==='priority'?(task.priority||'Medium'):String(task[field]||'');
      const live=field==='priority'?(current[index]||'Medium'):String(current[index]||'');
      if(live!==before)throw new Error('This task was updated elsewhere. Close, refresh and reopen it before saving.');
    }
    const response=await fetch(`${base}:batchUpdate`,{method:'POST',headers:{...auth,'Content-Type':'application/json'},body:JSON.stringify({valueInputOption:'RAW',data:changes.map(([column,,value])=>({range:cell(column),values:[[value]]}))})});
    if(!response.ok){let message='HTTP '+response.status;try{message=(await response.json()).error?.message||message;}catch(_){}throw new Error(message);}
    const verify=await fetch(`${base}/${encodeURIComponent(`'Tasks'!A${task.row}:J${task.row}`)}`,{headers:auth});
    if(!verify.ok)throw new Error('Save sent, but verification failed. Refresh the app before retrying.');
    const saved=(await verify.json()).values?.[0]||[];
    if(saved[0]!==task.id||changes.some(([column,,value])=>String(saved[column.charCodeAt(0)-65]||'')!==String(value||'')))throw new Error('Save could not be verified. Refresh the app before retrying.');
    changes.forEach(([,field,value])=>{task[field]=value;const latest=tasks.find(t=>t.id===task.id);if(latest)latest[field]=value;});
    saveCache(tasks);render();setStatus('Saved and verified.');
  }
  async function saveTaskNotes(task,text){
    if(detailSaving)return;
    const value=text||'';
    if(value===(task.notes||'')){showTaskMode('read');return;}
    setDetailSaving(true);modalFeedback('Saving notes…');
    try{await saveDetailFields(task,[['F','notes',value]]);if(detailTask===task){refreshTaskModal(task);showTaskMode('read');modalFeedback('Notes saved.');}}
    catch(e){modalFeedback('Notes save failed: '+e.message,true);}
    finally{setDetailSaving(false);}
  }

  async function flushQueue(){const q=getQueue();if(!q.length||!accessToken||!navigator.onLine)return;setStatus(`Syncing ${q.length} queued change(s)…`);for(const item of q){try{const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${item.column}${item.row}?valueInputOption=RAW`,{method:'PUT',headers:{Authorization:`Bearer ${accessToken}`,'Content-Type':'application/json'},body:JSON.stringify({values:[[item.value]]})});if(!res.ok)throw new Error('HTTP '+res.status);}catch(e){setStatus('Some queued changes failed to sync — will retry next time.');return;}}clearQueue();setStatus('All queued changes synced.');}

  function normalizeDue(due){if(!due)return'';if(/^\d{4}-\d{2}-\d{2}$/.test(due))return due;const m=due.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);return m?`${m[3]}-${m[1].padStart(2,'0')}-${m[2].padStart(2,'0')}`:'';}
  function isOverdue(t){if(t.recurrence)return false;const norm=normalizeDue(t.due);return !t.done&&!!norm&&norm<todayStr();}
  function isToday(t){if(t.todayFlag==='FALSE')return false;if(t.todayFlag==='TRUE')return true;return CFG.dueDateImpliesToday ? normalizeDue(t.due)===todayStr() : false;}

  function taskMetaText(task){return [labelTag(task.tag),task.priority,task.due?`Due ${task.due}`:'',task.recurrence?`Recurring ${task.recurrence}`:''].filter(Boolean).join(' · ');}
  function categoryOptions(task){
    const select=document.getElementById('task-modal-category');
    select.replaceChildren();
    const original=String(task.tag||'');
    const codes=Object.keys(taxonomy);
    const option=(value,label)=>{const el=document.createElement('option');el.value=value;el.textContent=label;return el;};
    select.append(option('','Uncategorized'));
    if(original&&!codes.includes(original))select.append(option(original,'Current: '+labelTag(original)));
    for(const [root,label] of [['W','Work'],['P','Personal']]){
      const group=document.createElement('optgroup');group.label=label;
      group.append(option(root,label+' — general'));
      codes.filter(c=>c.startsWith(root+'.')).sort((a,b)=>a.localeCompare(b,undefined,{numeric:true})).forEach(code=>{
        const depth=code.split('.').length-2;
        group.append(option(code,'　'.repeat(Math.max(0,depth))+(taxonomy[code]||code)+' ('+code+')'));
      });
      select.append(group);
    }
    select.value=original;
  }
  function renderNotesReader(task){
    const reader=document.getElementById('task-notes-reader');
    reader.replaceChildren();
    const notes=String(task.notes||'');
    reader.classList.toggle('detail-empty',!notes.trim());
    if(!notes.trim()){reader.textContent='No notes yet.';return;}
    function appendLinkedText(parent,text){
      const pattern=/https?:\/\/[^\s<>"']+/g;
      let last=0;
      for(const match of text.matchAll(pattern)){
        const raw=match[0],url=raw.replace(/[.,;:!?]+$/,'');
        parent.append(document.createTextNode(text.slice(last,match.index)));
        const a=document.createElement('a');a.href=url;a.target='_blank';a.rel='noopener noreferrer';a.textContent=url;parent.append(a);
        parent.append(document.createTextNode(raw.slice(url.length)));last=match.index+raw.length;
      }
      parent.append(document.createTextNode(text.slice(last)));
    }
    const paragraphs=notes.replace(/\r\n?/g,'\n').split(/\n{2,}|(?:\n)(?=\d{4}-\d{2}-\d{2}:)/);
    for(const text of paragraphs){
      const p=document.createElement('p');const dated=text.match(/^(\d{4}-\d{2}-\d{2}):\s*/);
      if(dated){const date=document.createElement('span');date.className='note-date';date.textContent=dated[1];p.append(date);appendLinkedText(p,text.slice(dated[0].length));}
      else appendLinkedText(p,text);
      reader.append(p);
    }
  }
  function showTaskMode(mode){
    for(const [id,value] of [['task-modal-read','read'],['task-modal-edit','edit'],['task-modal-notes-edit','notes']])document.getElementById(id).hidden=value!==mode;
    modalFeedback('');
    if(mode==='edit')document.getElementById('task-modal-name').focus();
    if(mode==='notes')document.getElementById('task-modal-notes').focus();
  }
  function refreshTaskModal(task){
    document.getElementById('task-modal-title').textContent=task.task;
    document.getElementById('task-modal-meta').textContent=taskMetaText(task);
    document.getElementById('task-modal-name').value=task.task;
    document.getElementById('task-modal-priority').value=['High','Medium','Low'].includes(task.priority)?task.priority:'';
    document.getElementById('task-modal-due').value=normalizeDue(task.due);
    categoryOptions(task);
    document.getElementById('task-modal-notes').value=task.notes||'';
    renderNotesReader(task);
  }
  function openTaskModal(task){
    if(detailSaving)return;
    document.getElementById('new-task-fields').hidden=true;
    document.getElementById('task-details-save').textContent='Save task';
    detailTask=task;refreshTaskModal(task);showTaskMode('read');
    document.getElementById('task-modal').style.display='flex';
    document.getElementById('task-modal-close').focus();
  }
  function openAddTask(){
    if(detailSaving)return;
    addingTask=true;
    detailTask=null;
    const [,task='',tag='',due='',priority='Medium',notes='',,today=false]=pendingTask?.values||[];
    refreshTaskModal({task,tag,due,priority});
    document.getElementById('task-modal-title').textContent='Add task';
    document.getElementById('task-modal-meta').textContent='';
    document.getElementById('new-task-fields').hidden=false;
    document.getElementById('new-task-notes').value=notes;
    document.getElementById('new-task-today').checked=today;
    document.getElementById('task-modal').style.display='flex';
    showTaskMode('edit');
    setDetailSaving(false);
    if(pendingTask)document.getElementById('task-details-save').focus();
  }

  function nextTaskId(rows){
    const highest=rows.reduce((largest,row)=>{
      const number=Number(/^T-(\d+)$/.exec(row[0])?.[1]||0);
      return Math.max(largest,number);
    },0);
    return 'T-'+String(highest+1).padStart(4,'0');
  }

  function expireGoogleSession(){
    accessToken=null;
    localStorage.removeItem(TOKEN_KEY);
    document.getElementById('connect-btn').style.display='';
  }

  async function appendAndVerifyTask(fields){
    const base=`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values`;
    const headers={Authorization:`Bearer ${accessToken}`,'Content-Type':'application/json'};
    if(!pendingTask){
      const rows=await readTaskRows();
      if(rows[0]?.[0]!=='Task ID'||rows[0][1]!=='Task')throw new Error('The task sheet could not be identified.');
      const values=[nextTaskId(rows),...fields];
      pendingTask={values};
      const range=encodeURIComponent("'Tasks'!A:J");
      let response;
      try{
        response=await fetch(`${base}/${range}:append?valueInputOption=RAW&insertDataOption=INSERT_ROWS`,{
          method:'POST',headers,body:JSON.stringify({values:[values]})
        });
      }catch{
        // The server may have saved the row even though the response was lost.
      }
      if(response?.status>=400&&response.status<500&&response.status!==408){
        pendingTask=null;
        if(response.status===401){
          expireGoogleSession();
          throw new Error('Google sign-in expired.');
        }
        throw new Error('Google Sheets rejected the save (HTTP '+response.status+').');
      }
      if(response?.ok){
        const result=await response.json().catch(()=>null);
        pendingTask.row=Number(/!A(\d+):/.exec(result?.updates?.updatedRange)?.[1]||0);
      }
    }

    const rows=await readTaskRows();
    const {values,row}=pendingTask;
    const matching=rows.filter(entry=>entry[0]===values[0]);
    const exactMatch=entry=>entry&&values.every((value,i)=>{
      const cell=String(entry[i]??'');
      return typeof value==='boolean'?cell.toUpperCase()===String(value).toUpperCase():cell===value;
    });
    if(matching.length===1&&exactMatch(matching[0])){
      pendingTask=null;
      loadTaskRows(rows);
      return;
    }
    if(matching.length>1&&row&&exactMatch(rows[row-1])){
      // Another writer picked the same ID. Update only the row returned by our append.
      const id=nextTaskId(rows);
      const cell=encodeURIComponent(`'Tasks'!A${row}`);
      const response=await fetch(`${base}/${cell}?valueInputOption=RAW`,{
        method:'PUT',headers,body:JSON.stringify({values:[[id]]})
      });
      if(!response.ok)throw new Error('The new task has an ID conflict. Check the task sheet before trying again.');
      pendingTask.values=[id,...values.slice(1)];
      const refreshed=await readTaskRows();
      if(refreshed.filter(entry=>entry[0]===id).length===1&&refreshed[row-1]?.[0]===id){
        pendingTask=null;
        loadTaskRows(refreshed);
        return;
      }
    }
    throw new Error('The save is unconfirmed. Use Check save to look for the task again.');
  }

  async function submitNewTask(){
    if(detailSaving)return;
    const form=document.getElementById('task-modal-edit');
    const title=form.querySelector('#task-modal-name').value.trim();
    if(!title){
      modalFeedback('Enter a task title.',true);
      form.querySelector('#task-modal-name').focus();
      return;
    }
    if(!navigator.onLine){
      modalFeedback('Reconnect to the internet to add this task.',true);
      return;
    }
    if(!loadValidToken()){
      modalFeedback(tokenClient?'Connect to Google, then submit the task again.':'Google sign-in is unavailable. Refresh the app when online.',true);
      connect();
      return;
    }
    const fields=[
      title,form.querySelector('#task-modal-category').value,form.querySelector('#task-modal-due').value,
      form.querySelector('#task-modal-priority').value,form.querySelector('#new-task-notes').value,
      false,form.querySelector('#new-task-today').checked
    ];
    setDetailSaving(true);
    modalFeedback(pendingTask?'Checking save…':'Adding task…');
    try{
      const save=()=>appendAndVerifyTask(fields);
      if(navigator.locks)await navigator.locks.request(PREFIX+'_add_task',save);
      else await save();
    }catch(error){
      const button=pendingTask?'Check save':'Add task';
      const message=!accessToken?'Google sign-in expired. Press '+button+' to reconnect.':
        pendingTask&&/^HTTP /.test(error.message)?'The save is unconfirmed. Use Check save to look for the task again.':error.message;
      modalFeedback(message,true);
      return;
    }finally{
      setDetailSaving(false);
    }
    closeTaskModal();
    setTab(fields[6]?'today':'tasks');
    const domain=document.getElementById('task-domain');
    if(domain.value!=='all'&&projectFor({tag:fields[1]}).domain!==domain.value){
      domain.value='all';
      render();
    }
    setStatus('Task added.');
  }

  async function saveTaskDetails(){
    const task=detailTask;
    if(!task||detailSaving)return;
    const nameInput=document.getElementById('task-modal-name');
    const title=nameInput.value.trim(),priority=document.getElementById('task-modal-priority').value;
    const tag=document.getElementById('task-modal-category').value,due=document.getElementById('task-modal-due').value;
    if(!title){modalFeedback('Task title cannot be empty.',true);nameInput.focus();return;}
    if(tag!==task.tag&&tag!==''&&tag!=='P'&&tag!=='W'&&!Object.hasOwn(taxonomy,tag)){modalFeedback('Choose a valid category.',true);return;}
    const changes=[];
    if(title!==task.task)changes.push(['B','task',title]);
    if(tag!==String(task.tag||''))changes.push(['C','tag',tag]);
    if(due!==normalizeDue(task.due))changes.push(['D','due',due]);
    if(priority!==task.priority)changes.push(['E','priority',priority]);
    if(!changes.length){showTaskMode('read');return;}
    setDetailSaving(true);modalFeedback('Saving task…');
    try{await saveDetailFields(task,changes);if(detailTask===task){refreshTaskModal(task);showTaskMode('read');modalFeedback('Task saved.');}}
    catch(e){modalFeedback('Task save failed: '+e.message,true);}
    finally{setDetailSaving(false);}
  }
  function closeTaskModal(){
    if(detailSaving)return;
    document.getElementById('task-modal').style.display='none';detailTask=null;
    if(addingTask){
      addingTask=false;
      document.getElementById('add-task').focus();
    }
    if(pendingTask)setStatus('Task save is unconfirmed. Open Add task and choose Check save.');
  }

  function visibleTask(task) {
    if (task.recurrence) {
      // Keep the existing recurrence and weekly-quota rules, but hide today's completion.
      if (task.done) return false; // Retired recurring definitions remain suppressed.
      return recurringVisible(task) && (showCompleted || !recurringCompletedToday(task));
    }
    return showCompleted || !task.done;
  }

  const PRIORITY_ORDER = {high:0, medium:1, low:2};
  const rankPriority = t => PRIORITY_ORDER[String(t.priority || '').toLowerCase()] ?? 1;
  const completed = t => t.recurrence ? recurringCompletedToday(t) : t.done;
  const dateKey = t => {
    const d=normalizeDue(t.due);
    return /^\d{4}-\d{2}-\d{2}$/.test(d) ? d : '9999-99-99';
  };
  const PERSONAL_PROJECTS = [
    [null, /^P\.1\.2(?:\.|$)/i],
    ['Daily Household', /^(?:P\.2(?:\.(?:2|3)(?:\.|$)|$)|daily household|household routine)$/i, /^P\.2\.(?:2|3)(?:\.|$)/i],
    ['Health', /^(?:P\.4(?:\.|$)|health$)/i],
    ['RM', /^(?:P\.1\.1(?:\.|$)|rm$)/i],
    ['Finances', /^(?:P\.3(?:\.|$)|finances?$)/i],
    ['Home improvements', /^(?:P\.2\.(?:1|4)(?:\.|$)|home improvements?$|house repairs$)/i],
    ['Family', /^(?:P\.1(?:\.[3-6])?$|P\.1\.[3-6]\.|family$)/i],
    ['Friends', /^(?:P\.1\.7(?:\.|$)|friends$)/i],
    ['Travel', /^(?:P\.6(?:\.|$)|travel$)/i],
    ['Admin & errands', /^(?:P\.(?:5|7)(?:\.|$)|(?:personal )?admin(?:\s*(?:&|and)\s*errands)?$|errands$)/i],
  ];
  function personalProject(tags){
    // Bare parent tags are fallbacks, not overrides for a more specific code.
    const codes=tags.filter(tag=>/^P(?:\.|$)/i.test(tag));
    const specific=tags.filter(tag=>!codes.some(child=>child.startsWith(tag+'.')));
    const match=PERSONAL_PROJECTS.findIndex(([, ...rules])=>specific.some(tag=>rules.some(rule=>rule.test(tag))));
    if(match<0)return null;
    return {label:PERSONAL_PROJECTS[match][0] || taxonomy['P.1.2'] || 'School & activities',domain:'personal',order:10+match};
  }

  function projectFor(t){
    const tags=String(t.tag||'').split(/[·/]/).map(x=>x.trim()).filter(Boolean);
    if(tags.some(tag=>/^W\.1\.1(?:\.|$)/.test(tag)||/^(ssfb|swimmable (san francisco|sf) bay)(\s|$)/i.test(tag))) return {label:'SSFB',domain:'work',order:0};
    if(tags.some(tag=>/^carolina\s+(st\.?|street)$/i.test(tag))) return {label:'Carolina St.',domain:'work',order:1};
    if(tags.some(tag=>/^(?:P\.8(?:\.|$)|W\.1\.2(?:\.|$)|(?:civic & neighborhood engagement|community(?:\s*(?:&|and)\s*volunteering)?|volunteering)$)/i.test(tag))) return {label:'Community & volunteering',domain:'work',order:2};
    const code=tags.find(tag=>/^[WP](?:\.|$)/.test(tag));
    const personal=!code||code.startsWith('P')?personalProject(tags):null;
    if(personal)return personal;
    if(!code) return {label:tags[0]||'Uncategorized',domain:'other',order:40};
    const domain=code.startsWith('W')?'work':'personal';
    const label=code.length>1?(taxonomy[code]||code):(domain==='work'?'General work':'General personal');
    return {label,domain,order:domain==='work'?3:30};
  }
  const compareProjects=(a,b)=>a.order-b.order||a.label.localeCompare(b.label,undefined,{numeric:true,sensitivity:'base'});
  function compareTasks(a,b){
    const doneOrder=Number(completed(a))-Number(completed(b));
    if(doneOrder) return doneOrder;
    const priority=rankPriority(a)-rankPriority(b), due=dateKey(a).localeCompare(dateKey(b));
    const title=a.task.localeCompare(b.task,undefined,{numeric:true,sensitivity:'base'});
    if(sortMode==='date') return due||priority||title;
    if(sortMode==='project') return compareProjects(projectFor(a),projectFor(b))||priority||due||title;
    if(sortMode==='category') return getCategoryLabel(a.tag).localeCompare(getCategoryLabel(b.tag),undefined,{numeric:true})||priority||due||title;
    return priority||due||title;
  }

  function taskRow(t){
    const checked=completed(t), pinned=isToday(t), progress=t.recurrence?recurringProgress(t):'';
    const row=document.createElement('div');
    row.className='item'+(checked?' done':'');
    const meta=[labelTag(t.tag),!t.recurrence&&t.due?'Due '+t.due:'',rankPriority(t)===0?'High priority':'',progress?progress+' this week':''].filter(Boolean);
    row.innerHTML=`<label class="check-hit"><input type="checkbox" aria-label="Complete: ${escapeHtml(t.task)}" ${checked?'checked':''}/></label><div class="content"><div class="label">${escapeHtml(t.task)}${t.notes?' <span class="note-flag" title="Has notes">📝</span>':''}</div>${meta.length?`<div class="proj">${escapeHtml(meta.join(' · '))}</div>`:''}</div><button type="button" class="today-btn ${pinned?'active':''}" aria-pressed="${pinned}" aria-label="${pinned?'Unpin from Today':'Pin to Today'}" title="${pinned?'Unpin from Today':'Pin to Today'}"></button>`;
    row.querySelector('.check-hit').addEventListener('click',e=>e.stopPropagation());
    row.querySelector('input').addEventListener('change',e=>toggleDone(t,e.target.checked));
    row.querySelector('.today-btn').addEventListener('click',e=>{e.stopPropagation();toggleTodayShared(t,!pinned);});
    const content=row.querySelector('.content');
    content.tabIndex=0;
    content.setAttribute('role','button');
    content.addEventListener('keydown',e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();openTaskModal(t);}});
    row.addEventListener('click',()=>openTaskModal(t));
    return row;
  }

  function render(){
    if(activeTab==='board'){renderBoard();return;}
    const container=document.getElementById('tasks'), base=tasks.length?tasks:loadCache();
    container.replaceChildren();
    if(!base.length){container.innerHTML='<p class="empty">No tasks loaded yet. Connect to Google to sync.</p>';return;}
    const domain=document.getElementById('task-domain').value;
    const matchesDomain=t=>domain==='all'||projectFor(t).domain===domain;
    const selected=base.filter(t=>visibleTask(t)&&matchesDomain(t)&&(activeTab!=='today'||isToday(t)));
    const items=selected.sort(compareTasks);
    function group(title,rows){
      if(!rows.length)return;
      const h=document.createElement('h3');h.className='group-head';h.textContent=title;container.append(h);
      container.append(...rows.map(taskRow));
    }
    function groupByProject(rows){
      const buckets=new Map();
      for(const t of rows){
        const p=projectFor(t),key=p.domain+'|'+p.label;
        if(!buckets.has(key))buckets.set(key,{p,rows:[]});
        buckets.get(key).rows.push(t);
      }
      const domains={work:'Work',personal:'Personal',other:'Other'};
      let lastDomain='';
      for(const {p,rows} of [...buckets.values()].sort((a,b)=>compareProjects(a.p,b.p))){
        if(p.domain!==lastDomain){
          const h=document.createElement('h2');h.className='project-domain';h.textContent=domains[p.domain];container.append(h);lastDomain=p.domain;
        }
        group(p.label,rows);
      }
    }
    if(activeTab==='today'){
      const header=document.createElement('header');header.className='today-head';
      const title=document.createElement('h2');title.textContent='Today';
      const sub=document.createElement('p');
      const open=items.filter(t=>!completed(t));
      sub.textContent=open.length?open.length+' pinned and open':'Nothing open is pinned in this view.';
      header.append(title,sub);container.append(header);
      if(sortMode==='project')groupByProject(open);
      else{
        group('Top priorities',open.filter(t=>rankPriority(t)===0));
        group('If time allows',open.filter(t=>rankPriority(t)!==0));
      }
      group('Completed',items.filter(completed));
      if(!open.length){
        const all=document.createElement('button');all.type='button';all.className='view-link';all.textContent='Browse all tasks';
        all.addEventListener('click',()=>{document.getElementById('task-domain').value='all';setTab('tasks');document.getElementById('tab-tasks').focus();});
        container.append(all);
      }
    }else if(items.length){
      if(sortMode==='project')groupByProject(items);
      else if(sortMode==='category'){
        const groups=new Map();
        for(const t of items){const key=getCategoryLabel(t.tag);if(!groups.has(key))groups.set(key,[]);groups.get(key).push(t);}
        for(const [key,rows] of [...groups].sort(([a],[b])=>a.localeCompare(b,undefined,{numeric:true}))) group(key,rows);
      }else container.append(...items.map(taskRow));
    }else container.innerHTML='<p class="empty">No tasks match this view.</p>';
  }

  function yearProgressPct(dateStr){if(!dateStr)return null;const d=new Date(dateStr+(dateStr.length===10?'T12:00:00':''));if(Number.isNaN(d.getTime()))return null;const start=new Date(d.getFullYear(),0,1),end=new Date(d.getFullYear(),11,31);return Math.round(((d-start)/(end-start))*100);}
  function getTopLevelCodes(root){return Object.keys(taxonomyParent).filter(code=>taxonomyParent[code]===root).sort();}
  function renderBoard(){const container=document.getElementById('tasks');container.innerHTML='';const list=board.length?board:JSON.parse(localStorage.getItem(BOARD_CACHE_KEY)||'[]');function card(p){const el=document.createElement('div');el.className='board-card priority-'+(p.priority||'Medium').toLowerCase()+(p.stage==='Untracked'?' untracked':'');const pct=yearProgressPct(p.milestoneDate),codeLabel=taxonomy[p.code]?' · '+taxonomy[p.code]:'';el.innerHTML=`<div class="board-head"><span class="board-code">${escapeHtml(p.code+codeLabel)}</span><span class="board-stage">${escapeHtml(p.stage)}</span></div><div class="board-name">${escapeHtml(p.name)}</div>${p.nextUp?`<div class="board-next">${escapeHtml(p.nextUp)}</div>`:''}${pct!==null?`<div class="board-track"><div class="board-marker" style="left:${pct}%"></div></div><div class="board-date">${escapeHtml(p.milestoneDate)}</div>`:''}${p.notes?`<div class="board-notes">${escapeHtml(p.notes)}</div>`:''}`;return el;}function section(title,root){let items;if(boardMode==='all'){const tracked={};list.forEach(p=>{if(!tracked[p.code])tracked[p.code]=p;});items=getTopLevelCodes(root).map(code=>tracked[code]||{code,name:taxonomy[code]||code,domain:root,stage:'Untracked',priority:'Low',nextUp:'',notes:'',milestoneDate:'',updated:'',show:true});}else items=list.filter(p=>p.domain===root&&p.show);if(!items.length)return;const h=document.createElement('div');h.className='group-head';h.textContent=title;container.appendChild(h);const order={Milestone:0,Active:1,Scoping:2,Waiting:3,'Wrapping up':4,Monitor:5,'On-hold':6,Untracked:7};items.sort((a,b)=>(order[a.stage]??5)-(order[b.stage]??5)||a.code.localeCompare(b.code,undefined,{numeric:true}));items.forEach(p=>container.appendChild(card(p)));}section('Work','W');section('Personal','P');if(!(boardMode==='all'?(getTopLevelCodes('W').length||getTopLevelCodes('P').length):list.some(p=>p.show)))container.innerHTML='<p class="empty">No board data loaded yet.</p>';}

  function setTab(tab){
    activeTab=tab;
    if(tab!=='board'){sortMode=sortByView[tab];document.getElementById('task-sort').value=sortMode;}
    for(const name of ['today','tasks','board']){
      const button=document.getElementById('tab-'+name);
      button.classList.toggle('active',tab===name);
      button.setAttribute('aria-pressed',String(tab===name));
    }
    document.getElementById('sort-controls').style.display=tab==='board'?'none':'flex';
    document.getElementById('board-controls').style.display=tab==='board'?'flex':'none';
    render();
  }

  function bindEvents(){
    document.getElementById('connect-btn').addEventListener('click',connect);
    document.getElementById('add-task').addEventListener('click',openAddTask);
    for(const name of ['today','tasks','board']) document.getElementById('tab-'+name).addEventListener('click',()=>setTab(name));
    document.getElementById('task-sort').addEventListener('change',e=>{sortMode=e.target.value;sortByView[activeTab]=sortMode;render();});
    document.getElementById('task-domain').addEventListener('change',render);
    ['tracked','all'].forEach(mode=>document.getElementById('board-'+mode).addEventListener('click',()=>{boardMode=mode;['tracked','all'].forEach(m=>document.getElementById('board-'+m).classList.toggle('active',m===mode));render();}));
    document.getElementById('show-completed').addEventListener('click',()=>{
      showCompleted=!showCompleted;
      const btn=document.getElementById('show-completed');
      btn.classList.toggle('active',showCompleted);
      btn.setAttribute('aria-pressed',String(showCompleted));
      btn.textContent=showCompleted?'Hide completed':'Show completed';
      render();
    });
    document.getElementById('task-modal-close').addEventListener('click',closeTaskModal);document.getElementById('task-modal').addEventListener('click',e=>{if(e.target.id==='task-modal')closeTaskModal();});document.getElementById('task-modal-edit').addEventListener('submit',e=>{e.preventDefault();if(addingTask)submitNewTask();else saveTaskDetails();});document.getElementById('task-notes-save').addEventListener('click',()=>{if(detailTask)saveTaskNotes(detailTask,document.getElementById('task-modal-notes').value);});
    document.getElementById('task-details-edit').addEventListener('click',()=>{if(detailTask){refreshTaskModal(detailTask);showTaskMode('edit');}});
    document.getElementById('task-notes-edit').addEventListener('click',()=>{if(detailTask){refreshTaskModal(detailTask);showTaskMode('notes');}});
    ['task-details-cancel','task-notes-cancel'].forEach(id=>document.getElementById(id).addEventListener('click',()=>{if(addingTask)closeTaskModal();else if(detailTask&&!detailSaving){refreshTaskModal(detailTask);showTaskMode('read');}}));
    document.addEventListener('keydown',event=>{if(event.key==='Escape'&&(addingTask||detailTask)&&!detailSaving)closeTaskModal();});
  }

  function boot(){injectShell();tasks=loadCache();recurringCompletions=loadRecurringCache();const c=loadTaxonomyCache();taxonomy=c.labels||{};taxonomyParent=c.parents||{};board=JSON.parse(localStorage.getItem(BOARD_CACHE_KEY)||'[]');render();bindEvents();if(typeof google==='undefined'||!google.accounts?.oauth2)setStatus('Google sign-in library did not load. Refresh when online.');else initAuth();}

  window.addEventListener('online',()=>{setStatus('Back online, syncing…');if(accessToken)Promise.all([fetchTaxonomy(),fetchBoard(),fetchRecurringCompletions()]).then(fetchTasks);});window.addEventListener('offline',()=>setStatus('Offline — showing cached data.'));
  if('serviceWorker'in navigator)window.addEventListener('load',()=>navigator.serviceWorker.register('./service-worker.js',{updateViaCache:'none'}).then(reg=>reg.update()).catch(()=>{}));
  window.addEventListener('load',boot);
})();
