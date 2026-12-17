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
  const TASK_RANGE = "'Tasks'!A:Q";
  const SOURCE_HEADERS = ['Created By','Status Updates','Source URL'];
  const hasSourceColumns = headers => SOURCE_HEADERS.every((header,index)=>headers?.[index]===header);
  const TAXONOMY_RANGE = CFG.ranges?.taxonomy || 'A:E';
  const BOARD_RANGE = CFG.ranges?.board || 'A:J';
  const RECURRING_RANGE = CFG.ranges?.recurring || "'Recurring Completions'!A:B";
  const SCOPES = 'https://www.googleapis.com/auth/spreadsheets';
  const PREFIX = (CFG.storagePrefix || 'tasks_app').replace(/[^a-z0-9_-]/gi, '_').toLowerCase();

  const CACHE_KEY = `${PREFIX}_tasks_cache_status`;
  const TAXONOMY_CACHE_KEY = `${PREFIX}_taxonomy_cache`;
  const BOARD_CACHE_KEY = `${PREFIX}_board_cache`;
  const RECURRING_CACHE_KEY = `${PREFIX}_recurring_completions_cache`;
  const QUEUE_KEY = `${PREFIX}_tasks_pending_writes`;
  const TOKEN_KEY = `${PREFIX}_tasks_token_cache`;

  let activeTab = 'today';
  let focusedCategory = '';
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
  let clearStatusOnSave = false;
  let addingTask = false;
  let pendingTask = null;
  const priorityWrites = new Set();
  const priorityDrafts = new Map();
  const PRIORITY_SETTLE_MS = 1200;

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
        #task-modal-category,#task-modal-secondary,#task-modal-due{width:100%;font:inherit;font-size:14px;border:1px solid #d0cfc8;border-radius:8px;padding:10px;background:#fff;color:inherit}
        .modal-box{max-height:90vh;max-height:90dvh}.detail-label{display:block}.detail-text{font-size:15px;line-height:1.7;overflow-wrap:anywhere;padding:12px 14px;white-space:normal}.detail-text p{white-space:pre-wrap;margin:0 0 .9em}.detail-text p:last-child{margin-bottom:0}.detail-text a{color:var(--app-accent);text-decoration:underline}.detail-text .note-date{display:block;font-weight:650;font-size:13px;color:#777;margin-bottom:4px}.detail-actions button:disabled{opacity:.55;cursor:default}.detail-fields{display:grid;grid-template-columns:1fr 1fr;gap:8px}.detail-fields .wide{grid-column:1/-1}.modal-heading{display:flex;align-items:flex-start;justify-content:space-between;gap:12px}.modal-heading button{font:inherit;border:0;background:transparent;color:inherit;padding:4px 8px;cursor:pointer}.detail-feedback{font-size:13px;line-height:1.4;margin-top:8px;color:#777;white-space:pre-wrap}.detail-feedback.error{color:#d32f2f}
        @media(prefers-color-scheme:dark){#task-modal-category,#task-modal-secondary,#task-modal-due{background:#252523;color:#e8e6df;border-color:#333}.detail-text a{color:#75d5bf}.detail-text .note-date,.detail-feedback{color:#aaa}.detail-feedback.error{color:#ff8a80}}
        @media(prefers-color-scheme:dark){body{background:#1c1c1a;color:#e8e6df}.group-head{color:#888;border-bottom-color:#333}.item{border-bottom-color:#2e2e2b}.label{color:#e8e6df}.item.done .label{color:#666}.proj,.subhead{color:#888}.tab-bar button,#sort-controls button,#board-controls button{background:#252523;border-color:#333;color:#999}.tab-bar button.active{background:#e8e6df;color:#1a1a18;border-color:#e8e6df}.board-card{border-color:#333}.board-stage{background:#252523;color:#999}.board-name{color:#e8e6df}.board-next{color:#ccc}.modal-box{background:#1c1c1a}.detail-text,#task-modal-notes,#task-modal-name,#task-modal-priority{background:#252523;color:#e8e6df;border-color:#333}.secondary{background:#252523;color:#aaa}}
        .tab-bar button,#sort-controls button,#sort-controls select,.view-link{min-height:44px}
        .app-header #add-task{margin-left:auto;min-height:44px;padding:8px 14px;border:0;border-radius:8px;font:inherit;font-size:14px;cursor:pointer}
        .pin-task{display:flex;align-items:center;gap:8px;min-height:44px;font-size:14px}.pin-task input{accent-color:var(--app-accent)}
        #sort-controls{align-items:center;column-gap:10px;row-gap:5px}
        #sort-controls label{display:flex;align-items:center;gap:5px;font-size:13px;font-weight:600}
        #sort-controls select,.view-link{font:inherit;font-size:14px;color:#242421;background:#fff;border:1px solid #c9c8c0;border-radius:9px;padding:6px 9px}
        [hidden]{display:none!important} .view-link{cursor:pointer;margin-top:10px}
        .today-head{margin:.75rem 0 .5rem}.today-head h2{font-size:24px;font-weight:650;letter-spacing:-.03em}.today-head p{font-size:13px;color:#62625b;margin-top:3px}
        .task-section{margin:.8rem 0;padding:.8rem clamp(.6rem,2.5vw,1rem);border-radius:10px;color:#191917;color-scheme:light}
        .task-section.ssfb,.category-panel.ssfb{background:#e1efff}
        .task-section.carolina,.category-panel.carolina{background:#ffead6}
        .task-section.gbd,.category-panel.gbd{background:#ddf4df}
        .task-section.dna,.category-panel.dna{background:#ffe1e1}
        .task-section.personal,.category-panel.personal{background:#efe4ff}
        .sort-section{margin-top:1.2rem}
        .sort-section+.sort-section{border-top:2px solid #000;padding-top:1.1rem}
        @media(prefers-color-scheme:dark){.sort-section>.project-domain{color:white}.sort-section+.sort-section{border-color:#eee}}
        .project-domain,.project-subcategory{border-radius:7px;font-weight:800;line-height:1.2}
        .project-domain{margin:0 0 .6rem;font-size:20px;letter-spacing:.09em;color:#000}
        .project-domain.section-subheading,.project-subcategory{margin:.65rem 0 .35rem;padding:.45rem .75rem;font-size:13px;letter-spacing:.06em}
        .project-subcategory{background:hsl(var(--project-hue) 66% 85%);color:hsl(var(--project-hue) 55% 18%)}
        .group-head{color:#5c5c55}.proj,.due-col,.empty{color:#66665f}.label{overflow-wrap:anywhere}
        .project-mark{--project-accent:hsl(var(--project-hue) 66% 36%)}
        .project-mark::before{content:'';display:inline-block;width:.6rem;height:.6rem;margin-inline-end:.4rem;border-radius:50%;background:var(--project-accent)}
        .project-category{font-size:13px;line-height:1.35;margin:.75rem 0 .2rem .35rem}
        .project-category-group{margin-inline-start:.9rem}
        @media(prefers-color-scheme:dark){.project-mark{--project-accent:hsl(var(--project-hue) 74% 67%)}.project-category{color:#b6b6ac}}
        .item{align-items:flex-start;padding:0 0 0 2px;gap:8px}.item .content{padding:11px 0}.item .label{font-size:15px;line-height:1.32}
        .item .proj{font-size:12px;line-height:1.32;margin-top:4px}
        .task-prompt{font-size:13px;line-height:1.45;color:#4b4b43;margin-top:4px;white-space:pre-wrap;overflow-wrap:anywhere}
        .task-body{flex:1;min-width:0}
        .item .content.has-source-actions{padding-bottom:5px}
        .task-source-actions{display:flex;flex-wrap:wrap;gap:6px;margin-bottom:9px}
        .source-action{display:inline-flex;align-items:center;padding:3px 7px;min-height:26px;border:1px solid #c9c8c0;border-radius:5px;background:transparent;color:#385685;font:inherit;font-size:11.5px;cursor:pointer;text-decoration:none}
        .source-action:hover,.source-action:focus-visible{background:#e8edff}
        #task-notes-reader{cursor:text}
        #notes-summary{font-size:12px;letter-spacing:normal;text-transform:none;color:inherit;margin-left:8px}
        #notes-history textarea{display:block;width:100%;min-height:110px;background:transparent;color:inherit;font:inherit;font-size:14px;line-height:1.5;padding:10px;border:1px solid #aaa9;border-radius:8px;resize:vertical;margin-top:8px}
        #new-note-update{font:inherit;font-size:13px;font-weight:600;color:var(--app-accent);border:0;background:transparent;cursor:pointer;padding:6px 0}
        #notes-history:empty{display:none}
        #task-notes-reader:focus-visible{outline:2px solid var(--app-accent);outline-offset:2px}
        #task-source-links{display:flex;gap:6px;flex-wrap:wrap;margin:4px 0}
        #task-source-links a{display:inline-block;background:#e3effb;color:#164d80;border-radius:6px;padding:8px 12px;overflow-wrap:anywhere;font-size:14px}
        #task-source-url{resize:vertical;font-size:13px}
        #task-status p{white-space:pre-wrap;overflow-wrap:anywhere;font-size:14px;line-height:1.5;margin:6px 0}
        #earlier-status summary,#source-editor summary{font-size:13px;cursor:pointer;padding:5px 0;color:var(--app-accent)}
        #latest-note-tip{position:fixed;z-index:40;margin:0;padding:10px 13px;max-width:min(380px,calc(100vw - 24px));max-height:40vh;overflow:auto;white-space:pre-wrap;overflow-wrap:anywhere;font-size:14px;line-height:1.45;background:#fffef5;color:#26251e;border:1px solid #d9d6c3;box-shadow:0 5px 20px #18263425;border-radius:8px;pointer-events:none}
        .note-flag{cursor:help;padding:3px}
        @media(prefers-color-scheme:dark){.source-action{border-color:#5b5b54;color:#a9c8ff}.source-action:hover,.source-action:focus-visible{background:#323c65}}
        .priority-flag{position:relative;width:16px;height:16px}
        .priority-flag::before,.priority-flag::after{content:'';position:absolute;top:0;left:0;background:currentColor}
        .priority-flag::before{width:2px;height:16px;border-radius:1px}
        .priority-flag::after{left:2px;width:14px;height:10px;clip-path:polygon(0 0,100% 0,76% 50%,100% 100%,0 100%)}
        .priority-flag.priority-high{color:#d31b32}.priority-flag.priority-medium{color:#ff7900}.priority-flag.priority-low{color:#ffcf00;filter:drop-shadow(0 0 .7px #855900)}
        #task-modal-prompt,#task-source-url{width:100%;padding:8px 10px;border:1px solid #d0cfc8;border-radius:8px;font:inherit;color:inherit;background:transparent}
        #task-modal-prompt{min-height:52px;resize:vertical}
        .tab-bar{flex-wrap:wrap}
        .category-branches{list-style:none;padding-left:14px}#category-tree>.category-branches{padding-left:0}
        .category-branches[data-depth="2"]{padding-left:clamp(18px,5vw,28px)}
        .category-row{display:flex;gap:8px;align-items:center;flex-wrap:wrap;padding:6px 0;border-bottom:1px solid #8884}
        .category-name{overflow-wrap:anywhere;min-width:0}
        .category-summary{display:flex;flex:1 1 12rem;align-items:center;gap:7px;min-width:0}
        .category-summary:is(.project-domain,.project-subcategory,.project-category){margin:0}
        .category-summary.project-domain .category-name{text-transform:uppercase}
        .category-summary.project-category{font-weight:700}
        .category-summary .category-name{font:inherit;overflow-wrap:anywhere}
        .category-count{display:inline-grid;place-items:center;flex:none;width:22px;height:22px;padding:0;border:0;border-radius:50%;font-family:inherit;font-size:11px;font-weight:650;font-variant-numeric:tabular-nums;color:#155648;background:#d9efe7;cursor:pointer}
        .category-count:hover,.category-count:focus-visible{outline:2px solid currentColor;outline-offset:2px}
        .category-task-back{margin-bottom:10px}
        .category-count[data-wide="true"]{width:27px;height:27px}
        @media(prefers-color-scheme:dark){.category-count{background:#224c3e;color:#d4f6e8}}
        .category-panel{margin:10px 0;padding:clamp(14px,3vw,22px);border-radius:10px;color:#191917;color-scheme:light}
        .category-panel .category-row{border-bottom-color:#0002}
        .category-buttons{display:flex;gap:6px;align-items:center;margin-left:auto;justify-content:flex-end;flex-wrap:wrap}
        .category-buttons .board-stage{appearance:none;border:none;font-family:inherit;line-height:normal;letter-spacing:normal;cursor:pointer;white-space:nowrap}
        .category-buttons .board-stage:hover{text-decoration:underline}
        .category-band.project-subcategory{display:flex;align-items:center;flex:1;min-width:0;gap:8px;margin:0;flex-wrap:wrap}
        .category-row .category-summary{flex:1 1 5rem}
        .category-band.project-subcategory,.category-branches:not([data-depth="1"])>li>.category-row{padding-right:12px}
        .category-buttons .source-action{font-family:inherit;font-size:11.5px;font-weight:400;line-height:1.2;letter-spacing:normal;text-transform:none;box-sizing:border-box;width:40px;height:26px;justify-content:center;flex:none}
        .category-band .category-summary{font:inherit;letter-spacing:inherit}
        .category-handle{-webkit-touch-callout:none;-webkit-user-select:none}
        .category-branches{margin-block:0}
        .category-drop-inside{background:#ffffff65}
        .category-option-buttons{display:grid;gap:8px}
        .category-option-buttons button{text-align:left;min-height:44px}
        .category-option-buttons .category-delete-option{color:#a51c22;border-color:#c88782}
        @media(prefers-color-scheme:dark){.category-option-buttons .category-delete-option{color:#ffb4ae;border-color:#935953}}
        .category-buttons button:disabled{opacity:.45;cursor:default}
        .category-handle{display:grid;place-items:center;width:20px;min-height:26px;flex:none;cursor:grab;touch-action:none;user-select:none}
        .category-handle::before{content:'';width:10px;height:15px;background:radial-gradient(circle,currentColor 1px,transparent 1.4px) 0 0/5px 5px}
        .category-drop-before{box-shadow:inset 0 3px var(--app-accent)}.category-drop-after{box-shadow:inset 0 -3px var(--app-accent)}
        .category-drop-inside{outline:2px solid var(--app-accent);outline-offset:-2px;border-radius:6px}
        .category-drag-source{opacity:.5}
        #category-dialog,#category-actions{width:min(92vw,480px);max-height:90dvh;margin:auto;padding:18px;border:0;border-radius:12px;background:white;color:inherit}
        #category-dialog::backdrop,#category-actions::backdrop{background:#0006}
        #category-dialog input,#category-dialog select{display:block;width:100%;font:inherit;color:inherit;background:transparent;padding:9px;border:1px solid #888;border-radius:7px}
        @media(prefers-color-scheme:dark){#category-dialog,#category-dialog option,#category-actions{background:#252523}}
        .detail-field-heading,.detail-field-buttons{display:flex;align-items:center;flex-wrap:wrap;gap:6px}
        .detail-field-heading{justify-content:space-between;margin-bottom:6px}
        .detail-field-heading .detail-label{margin-bottom:0}
        .detail-field-heading button:disabled{opacity:.55;cursor:default}
        #delete-check{width:min(90vw,380px);margin:auto;border:0;border-radius:14px;padding:20px;overflow-wrap:anywhere}
        #delete-check::backdrop{background:#0006}
        #delete-check .detail-actions{display:flex}
        #confirm-delete{background:#b7222c;color:white}
        #task-complete{width:100%;font:inherit;font-weight:600;border:1px solid #8abca8;border-radius:8px;background:#e1f4e9;color:#13583f;margin-top:10px;min-height:44px;cursor:pointer}
        #task-complete:disabled{opacity:.6;cursor:default}
        .detail-actions #task-delete{margin-right:auto;background:#ffebe9;color:#a51c22;font-weight:600}
        .detail-actions #task-accept{background:#dff5e8;color:#125931;font-weight:600}
        .detail-actions button{min-height:40px}
        @media(max-width:490px){.detail-actions{display:grid;grid-template-columns:1fr 1fr}.detail-actions #task-delete{margin:0}.detail-actions #task-details-save{grid-column:2}}
        .suggested-badge{display:inline-block;margin-inline-start:.35rem;padding:.05rem .35rem;border-radius:4px;background:#e8edff;color:#263e86;font-size:10px;font-weight:650;vertical-align:.1em}
        @media(prefers-color-scheme:dark){.task-prompt{color:#c9c8bf}#task-modal-prompt,#task-source-url{border-color:#5b5b54}.suggested-badge{background:#323c65;color:#e2e8ff}}
        .task-controls{display:grid;grid-template-columns:minmax(0,1fr) 44px 44px;flex:0 0 88px;min-width:0}
        .task-controls .priority-btn{grid-area:1/2}.task-controls .today-btn{grid-area:1/3}
        .task-controls .due-col{grid-column:1/-1;min-width:0;max-width:100%;white-space:normal;overflow-wrap:anywhere;margin:0;padding:0 0 8px;line-height:1.35;text-align:right;color:#434355;font-weight:550}
        .task-controls .due-col.overdue{color:#a11225}
        @media(min-width:540px){.task-controls{flex-basis:132px}}
        .drop-target{padding:5px;border-radius:6px;min-height:44px}
        .drop-target.drop-active{outline:2px solid #2463cb;background:#2463cb14}
        .item[draggable=true],.item[draggable=true] .content{cursor:grab}
        .item.dragging{opacity:.45}
        .move-date{grid-column:1/-1;width:100%;min-width:0;background:transparent;border:0;cursor:pointer;font:inherit;font-size:11.5px;border-radius:4px}
        .move-date:hover,.move-date:focus-visible{text-decoration:underline}
        .picker,.chips,#tag-filters{display:flex;align-items:center;gap:6px;flex-wrap:wrap}
        .picker select,#tag-filters select,#single-date{max-width:100%;background:transparent;color:inherit;border:1px solid #8887;border-radius:8px;padding:7px;font:inherit;font-size:13px}
        .picker select{flex:1;min-width:95px}.picker select option,#tag-filters option{color:CanvasText;background:Canvas}
        #repeat-info,#single-wrap,#primary-wrap{display:block;font-size:13px;margin-top:6px;line-height:1.45}
        #repeat-info{color:#13715e;font-weight:600}
        #ssfb-fields{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,190px),1fr));gap:10px}
        #tag-filters{margin:0 0 12px}#tag-filters select{font-size:12px;padding:5px}
        .chips{gap:4px;margin:4px 0}.chips:empty{display:none}
        .chip,.repeat-mark{font:500 11px/1.35 system-ui;border:0;border-radius:10px;padding:2px 7px;color:#244e76;background:#e3f0ff;letter-spacing:normal}
        .chip.partners{background:#d3f3e9;color:#185346}.repeat-mark{color:#574278;background:#efe5ff}
        button.chip{cursor:pointer;font-size:12px;min-height:28px}
        .stream-card{margin:6px 0 10px;border:1px solid #9995;border-radius:10px;padding:10px}
        .stream-card summary{cursor:pointer;font-size:13px;font-weight:600}
        .stream-card button{display:block;border:0;background:none;font:inherit;font-size:13px;text-align:left;color:inherit;cursor:pointer;padding:7px 0}
        #task-modal-feedback:not(:empty){position:sticky;bottom:0;background:Canvas;padding:7px}
        @media(prefers-color-scheme:dark){#repeat-info{color:#8cdfc6}}
        body{padding-bottom:calc(92px + env(safe-area-inset-bottom))}
        .app-header #add-task{position:fixed;right:max(16px,calc((100vw - 730px)/2));bottom:calc(17px + env(safe-area-inset-bottom));z-index:18;border-radius:24px;box-shadow:0 3px 12px #0d334434;padding:12px 19px}
        #move-anywhere:not([hidden]){bottom:calc(75px + env(safe-area-inset-bottom))}
        #undo-bar[hidden],#new-category[hidden]{display:none!important}
        .order-controls{display:flex;align-items:center;justify-content:space-between;gap:6px;flex-wrap:wrap;margin:10px 0}
        .order-mode{display:inline-flex;background:#8882;border-radius:20px;padding:3px}
        .order-mode button{font-weight:500;font-family:inherit;font-size:13px;border:none;background:none;color:inherit;padding:6px 12px;border-radius:17px;cursor:pointer}
        .order-mode [aria-pressed=true]{background:#245678;color:white}
        #personal-mode[aria-pressed=true]{background:#73489c}
        #new-category{color:inherit;border:1px solid #8887;border-radius:16px;padding:6px 10px;background:none;cursor:pointer}
        #assignment{width:min(92vw,420px);padding:20px;box-sizing:border-box;margin:auto;border:0;border-radius:14px;color:#191917;background:white}
        #assignment::backdrop{background:#16253666}
        #assignment label{display:block;font-size:13px;margin-top:14px}
        #assignment input,#assignment select{width:100%;box-sizing:border-box;padding:9px;margin-top:4px;font:inherit;font-size:16px;border:1px solid #aaa;border-radius:7px;color:#191917;background:white}
        #assignment footer{display:flex;gap:8px;justify-content:flex-end;margin-top:12px}
        #assignment-error{color:#a21d25;font-size:13px;margin-top:8px}
        .task-grip.category-handle{border:none;background:none;color:inherit;opacity:.65;padding:0;margin-top:4px;min-height:32px}
        [data-destination].drop-active{outline:2px solid #2463cb;outline-offset:-2px;background:#2463cb24;border-radius:5px}
        #move-anywhere{position:fixed;bottom:max(12px,env(safe-area-inset-bottom));left:50%;transform:translateX(-50%);background:#214f6e;color:white;z-index:120;padding:12px 18px;border-radius:20px;font-size:13px;white-space:nowrap}
        #move-anywhere.drop-active{background:#146e55}
        #undo-bar{position:sticky;top:6px;z-index:10;margin:8px 0;display:flex;align-items:center;gap:6px;background:#edf4f8;color:#30465b;border:1px solid #ccdce6;border-radius:10px;padding:4px 5px 4px 12px;box-shadow:0 2px 6px #18374c0b}
        #undo-message{flex:1;min-width:0;font-size:13px;line-height:1.4}
        #undo-label{display:block;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
        #show-note{display:block;font-size:12px}
        #undo-bar button{font:inherit;font-weight:600;font-size:14px;color:#204d70;background:#ffffffa8;border:1px solid #c5d7e4;border-radius:7px;padding:9px 11px;cursor:pointer;white-space:nowrap}
        #undo-bar button:hover,#undo-bar button:focus-visible{background:#fff;border-color:#5788aa}
        #undo-bar button:disabled{opacity:.6;cursor:default}
        @media(max-width:420px){#undo-bar{flex-wrap:wrap;justify-content:flex-end;padding:7px 9px}#undo-message{flex-basis:100%}#undo-label{white-space:normal;overflow-wrap:anywhere;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical}}
        @media(prefers-color-scheme:dark){#undo-bar{background:#354857;color:#f0f6fa;border-color:#526979}#undo-bar button{background:#dae9f4}}
        .item.task-located{background:#fff3b8;outline:2px solid #216da2;outline-offset:2px;border-radius:6px}
        .date-choices h3{overflow-wrap:anywhere}
        .date-choices{max-width:min(90vw,380px);max-height:80vh;overflow:auto;margin:auto;padding:16px;border:0;border-radius:14px}
        .date-choices::backdrop{background:#0005}
        .date-choices button{display:block;width:100%;padding:12px;text-align:left;border:0;border-bottom:1px solid #8884;background:transparent;color:inherit;cursor:pointer;font:inherit}
        .date-choices button:hover,.date-choices button:focus-visible{background:#2463cb22}
        .check-hit,.today-btn,.priority-btn{display:grid;place-items:center;width:44px;height:44px;min-width:44px;margin:0;flex:none;cursor:pointer}
        .priority-btn{border:0;border-radius:9px;background:transparent;color:#787871}
        .priority-btn:hover,.priority-btn:focus-visible{background:rgba(110,110,105,.12)}
        .priority-btn[aria-busy="true"]{cursor:progress;opacity:.55}
        .item input[type=checkbox]{margin:0;width:19px;height:19px}
        .item .today-btn{background:transparent;border:0;border-radius:9px;color:#2463cb}
        .today-btn::before{content:'';width:13px;height:13px;border:1.5px solid currentColor;border-radius:50%}
        .today-btn.active::before{background:currentColor}
        @media(prefers-color-scheme:dark){.item .today-btn{color:#78a9ff}}
        #tasks .task-section .item{border-bottom-color:rgba(0,0,0,.11)}
        #tasks .task-section .item .label,#tasks .task-section .project-category,.category-panel .project-category{color:#191917}
        #tasks .task-section .item.done .label,#tasks .task-section .proj{color:#55554d}
        #tasks .task-section .task-prompt{color:#4b4b43}
        #tasks .task-section .source-action,.category-panel .source-action{color:#385685;border-color:rgba(0,0,0,.24)}
        #tasks .task-section .source-action:hover,.category-panel .source-action:hover,#tasks .task-section .source-action:focus-visible,.category-panel .source-action:focus-visible{background:#fff}
        #tasks .task-section .today-btn{color:#2463cb}
        #tasks .task-section .project-mark{--project-accent:hsl(var(--project-hue) 66% 36%)}
        #status{margin:4px 0 10px;color:#66665f}#version-tag{font-size:10px;margin:0;color:#66665f}
        @media(max-width:400px){body{padding-inline:12px}.item{gap:4px}.item .due-col{font-size:10.5px}#sort-controls{gap:5px}#sort-controls select{padding-inline:5px}}
        @media(prefers-color-scheme:dark){#sort-controls select,.view-link{color:#e8e6df;background:#252523;border-color:#5b5b54}.today-head p,.group-head,.proj,.due-col,.empty,#status,#version-tag{color:#b6b6ac}.due-col.overdue{color:#ff8a80}}
      </style>`);

    document.body.innerHTML = `
      <div class="app-header"><img src="${escapeHtml(CFG.icon || './icon.jpg')}" class="app-image" alt="App"><h1 id="view-title">${escapeHtml(CFG.appName || 'Tasks')}</h1><button class="primary" id="add-task" type="button">+ Add task</button></div>
      <div id="version-tag">App code: ${escapeHtml(APP_VERSION)}</div>
      <div id="status" role="status">Loading…</div><button id="connect-btn">Connect to Google</button>
      <nav class="tab-bar" aria-label="Task views"><button type="button" id="tab-today" class="active" aria-pressed="true">Today</button><button type="button" id="tab-tasks" aria-pressed="false">All tasks</button><button type="button" id="tab-board" aria-pressed="false">Board</button><button type="button" id="tab-categories" aria-pressed="false">Categories</button></nav>
      <div class="order-controls"><div class="order-mode" role="group" aria-label="Category order"><button id="work-mode">Work</button><button id="personal-mode">Personal</button></div><button id="new-category">+ Category</button></div>
      <div id="move-anywhere" data-destination="choose" hidden>Drop to choose any category</div>
      <dialog id="assignment"><form id="assignment-form">
        <h3 id="assignment-title"></h3>
        <label><span id="assignment-label"></span><select required id="assignment-parent"></select></label>
        <label id="assignment-name-label">Category name<input id="assignment-name" maxlength="100" required></label>
        <p id="assignment-error" role="alert"></p>
        <footer><button id="assignment-cancel" type="button" class="source-action">Cancel</button><button class="primary" id="assignment-save">Add category</button></footer>
      </form></dialog>
      <div id="sort-controls">
        <label>Sort <select id="task-sort"><option value="priority">Priority</option><option value="date">Due Date</option><option value="project">Project</option></select></label>
        <label>Show <select id="task-domain"><option value="all">All categories</option><option value="ssfb">SSFB</option><option value="carolina">Carolina St.</option><option value="gbd">GBD</option><option value="dna">DNA</option><option value="personal">Personal</option></select></label>
        <button id="show-completed" type="button" aria-pressed="false">Show completed</button>
      </div>
      <div id="tag-filters"><select aria-label="Filter by project or workstream" id="stream-filter"></select><select aria-label="Filter by partner" id="partner-filter"></select><button class="source-action" id="reset-tags">Clear</button><small id="tag-total"></small></div>
      <div id="board-controls" style="display:none"><button id="board-tracked" class="active">Tracked Only</button><button id="board-all">All Categories</button></div>
      <div id="undo-bar" hidden><div id="undo-message" role="status"><span id="undo-label"></span><span id="show-note"></span></div><button type="button" id="show-task" title="Show task in this view">Show</button><button type="button" id="undo-task" aria-keyshortcuts="Meta+z Control+z" title="Undo last task action (⌘Z or Ctrl+Z)">↶ Undo</button></div>
      <div id="tasks"></div><div id="latest-note-tip" role="tooltip" hidden></div>
      <section id="category-page" aria-labelledby="view-title" hidden>
        <p id="category-status" class="detail-feedback" role="status" aria-live="polite"></p>
        <div id="category-tree"></div>
      </section>
      <dialog id="category-actions" aria-labelledby="category-actions-title">
        <h2 class="modal-title" id="category-actions-title"></h2>
        <div id="category-action-buttons" class="category-option-buttons"></div>
      </dialog>
      <dialog id="category-dialog" aria-labelledby="category-dialog-title">
        <h2 class="modal-title" id="category-dialog-title"></h2>
        <form id="category-form">
          <label id="category-rename-field" class="detail-section" hidden>Category name<input id="category-new-label" maxlength="150"></label>
          <label id="category-destination-field" class="detail-section" hidden>Destination<select id="category-destination"></select></label>
          <p class="detail-feedback" id="category-feedback" role="status" aria-live="polite"></p>
          <div class="detail-actions"><button type="button" id="category-cancel" class="secondary">Cancel</button><button type="submit" id="category-confirm" class="primary">Save</button></div>
        </form>
      </dialog>
      <dialog id="delete-check" aria-labelledby="delete-question">
        <h3 id="delete-question"></h3>
        <div class="detail-actions"><button type="button" id="keep-task" class="secondary" autofocus>Cancel</button><button type="button" id="confirm-delete">Delete</button></div>
      </dialog>
      <div id="task-modal"><div class="modal-box" role="dialog" aria-modal="true" aria-labelledby="task-modal-title">
        <div class="modal-heading"><div class="modal-title" id="task-modal-title"></div><button id="task-modal-close" type="button" aria-label="Close task">✕</button></div>
        <div class="detail-meta" id="task-modal-meta"></div>
        <form id="task-modal-edit">
          <div class="detail-fields">
            <div class="detail-section wide"><label class="detail-label" for="task-modal-name">Task title</label><input type="text" id="task-modal-name" maxlength="500" autocomplete="off"></div>
            <div class="detail-section"><label class="detail-label" for="task-modal-category">Primary category</label><select id="task-modal-category"></select></div>
            <div class="detail-section"><label class="detail-label" id="secondary-title" for="task-modal-secondary">Secondary category</label><select id="task-modal-secondary"></select></div>
            <div class="detail-section"><label class="detail-label" for="task-modal-priority">Priority</label><select id="task-modal-priority"><option value="High">High</option><option value="Medium">Medium</option><option value="Low">Low</option><option value="">Select Priority</option></select></div>
            <div class="detail-section" id="due-wrap"><label class="detail-label" for="task-modal-due" id="due-caption">Due date</label><input type="date" id="task-modal-due"></div>
            <div class="detail-section wide">
              <label class="detail-label" for="repeat">Repeat</label>
              <div class="picker"><select id="repeat"><option value="">Never</option><option>Daily</option><option>Weekdays</option><option value="quota">X times per week</option><option value="Weekly">Weekly</option><option value="MonthDay">Monthly on a date</option><option value="MonthWeek">Monthly on a weekday</option></select>
              <select id="quota" aria-label="Times per week"></select><select id="monthday" aria-label="Date of month"></select><select id="ordinal" aria-label="Week in month"></select><select id="weekday" aria-label="Weekday"></select></div>
              <label id="single-wrap">Move just the next occurrence <input type="date" id="single-date"></label>
              <output id="repeat-info" aria-live="polite"></output>
            </div>
            <div id="ssfb-fields" class="detail-section wide">
              <div><label class="detail-label" for="streams">Project / Workstream</label><div class="picker"><select id="streams"></select></div><div class="chips" id="streams-chips"></div>
              <label id="primary-wrap">★ Primary on Board <span class="picker"><select id="mainStream"></select></span></label></div>
              <div><label class="detail-label" for="partners">Partners</label><div class="picker"><select id="partners"></select></div><div class="chips" id="partners-chips"></div></div>
            </div>
            <div class="detail-section wide">
              <div class="detail-field-heading">
                <label class="detail-label" for="task-modal-prompt">Grover suggestions</label>
                <div class="detail-field-buttons">
                  <button class="source-action" type="button" id="generate-suggestion" title="Try a new suggestion using this task’s details">Generate</button>
                  <button class="source-action" type="button" id="clear-suggestion" aria-label="Clear Grover suggestions" disabled>Clear</button>
                </div>
              </div>
              <textarea id="task-modal-prompt" rows="2" placeholder="What’s the first step?"></textarea>
            </div>
            <div class="detail-section wide" id="task-status" hidden>
              <div class="detail-field-heading">
                <div class="detail-label">Status Updates</div>
                <button class="source-action" type="button" id="clear-status" aria-label="Clear status updates">Clear</button>
              </div>
              <p id="latest-status"></p>
              <details id="earlier-status"><summary>Earlier updates</summary><div id="status-history"></div></details>
            </div>
            <div class="detail-section wide">
              <label class="detail-label" for="task-source-url">Source links</label>
              <div id="task-source-links"></div>
              <details id="source-editor"><summary>Add or edit links</summary><textarea id="task-source-url" rows="2" placeholder="One link per line"></textarea></details>
            </div>
          </div>
          <div class="detail-section">
            <label class="detail-label" for="task-modal-notes">Notes<span id="notes-summary"></span></label>
            <div class="detail-text" id="task-notes-reader" role="group" tabindex="0" aria-label="Latest note. Press Enter to edit the full note history."></div>
            <button id="new-note-update" type="button" hidden>+ Add note</button>
            <textarea id="task-modal-notes" aria-label="Most recent note" placeholder="Add your note…"></textarea>
            <div id="notes-history"></div>
          </div>
          <label class="pin-task" id="new-task-pin" hidden><input type="checkbox" id="new-task-today"> Pin to Today</label>
          <div class="detail-actions">
            <button id="task-delete" type="button" hidden>Delete</button>
            <button id="task-accept" type="button" hidden>Accept task</button>
            <button id="task-details-cancel" type="button" class="secondary">Cancel</button><button id="task-details-save" type="submit" class="primary">Save</button></div>
          <button type="button" id="task-complete" hidden>Completed</button>
        </form>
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

  let resumeAdd=false;
  function initAuth(){
    if(!CLIENT_ID || CLIENT_ID.includes('REPLACE_')){ setStatus('OAuth client ID is not configured.'); return; }
    tokenClient=google.accounts.oauth2.initTokenClient({client_id:CLIENT_ID,scope:SCOPES,callback:(resp)=>{if(resp.error){resumeAdd=false;modalFeedback('Could not reconnect. Please try again.',true);setStatus('Sign-in failed: '+resp.error);return;}accessToken=resp.access_token;saveToken(accessToken,resp.expires_in);setStatus('Connected.');document.getElementById('connect-btn').style.display='none';Promise.all([fetchTaxonomy(),fetchBoard(),fetchRecurringCompletions()]).then(fetchTasks).then(()=>{if(resumeAdd&&addingTask){resumeAdd=false;submitNewTask();}});}});
    const cached=loadValidToken();
    if(cached){accessToken=cached;document.getElementById('connect-btn').style.display='none';setStatus('Connected (cached).');if(navigator.onLine)Promise.all([fetchTaxonomy(),fetchBoard(),fetchRecurringCompletions()]).then(fetchTasks);}else{const c=loadTaxonomyCache();taxonomy=c.labels||{};taxonomyParent=c.parents||{};}
  }
  function connect(){ if(tokenClient) tokenClient.requestAccessToken({prompt:''}); }

  async function fetchTaxonomy(){
    if(categoryMoves.length||categorySaving)return;
    const revision=categoryRefreshId;
    if(!accessToken||!navigator.onLine){const c=loadTaxonomyCache();taxonomy=c.labels||{};taxonomyParent=c.parents||{};return;}
    try{
      const categories=await readCategories();
      if(revision===categoryRefreshId)cacheCategories(categories);
    }catch(e){setStatus('Unable to refresh categories. '+e.message);}
  }
  const isTaxonomyCode = tag => byRoot.has(tag)||/^[WP](?:\.\d+)*$/.test(tag);
  const categoryHeaders=['Code','Label','Parent','Domain','Notes'];
  const taxonomySheet="'Taxonomy'";
  const categoryAuth=()=>({Authorization:'Bearer '+accessToken});
  const sheetsUrl=id=>'https://sheets.googleapis.com/v4/spreadsheets/'+id;
  const categoryOnline=()=>Boolean(accessToken&&navigator.onLine);
  const categoryRange=(tab,range)=>tab+'!'+range;
  const spreadsheetTab=(range,fallback)=>range.includes('!')?range.split('!')[0]:fallback;
  async function categoryRequest(id,path,body){
    const response=await fetch(sheetsUrl(id)+path,body===undefined?{headers:categoryAuth()}:{
      method:'POST',headers:{...categoryAuth(),'Content-Type':'application/json'},body:JSON.stringify(body)
    });
    if(!response.ok){
      if(response.status===401)expireGoogleSession();
      throw new Error('Google Sheets returned HTTP '+response.status+'.');
    }
    return response.json();
  }
  async function categoryRows(id,tab,range,headers){
    const result=await categoryRequest(id,'/values/'+encodeURIComponent(categoryRange(tab,range)));
    const rows=result.values||[];
    if(!headers.every((header,index)=>rows[0]?.[index]===header)){
      throw new Error('The column headers in '+tab+' have changed.');
    }
    return rows;
  }
  async function readCategories(){
    const rows=await categoryRows(TAXONOMY_SHEET_ID,taxonomySheet,'A1:E',categoryHeaders);
    const categories=rows.slice(1).map((row,index)=>({
      row:index+2,code:String(row[0]||'').trim(),label:String(row[1]||'').trim(),
      parent:String(row[2]||'').trim(),domain:String(row[3]||'').trim()
    })).filter(category=>category.code);
    if(new Set(categories.map(category=>category.code)).size!==categories.length){
      throw new Error('RG Taxonomy contains duplicate category codes.');
    }
    for(const category of categories){
      const visited=new Set([category.code]);
      let parent=category.parent;
      while(parent){
        if(visited.has(parent))throw new Error('RG Taxonomy contains a category that is its own ancestor.');
        visited.add(parent);
        parent=categories.find(row=>row.code===parent)?.parent;
      }
    }
    // Retain the original Work tree for old task IDs and program history.
    const parents=Object.fromEntries(categories.map(c=>[c.code,c.parent]));
    return Object.hasOwn(parents,'W-SSFB')?categories.filter(c=>categoryRoot(c.code,parents)!=='W'):categories;
  }
  function cacheCategories(categories){
    taxonomy=Object.fromEntries(categories.map(category=>[category.code,category.label||category.code]));
    taxonomyParent=Object.fromEntries(categories.map(category=>[category.code,category.parent]));
    saveTaxonomyCache({labels:taxonomy,parents:taxonomyParent});
  }
  function taxonomyOrder(){
    const codes=Object.keys(taxonomy);
    const parents=new Set(codes);
    const ordered=[];
    function add(code){
      if(ordered.includes(code))return;
      ordered.push(code);
      codes.filter(child=>taxonomyParent[child]===code).forEach(add);
    }
    codes.filter(code=>!parents.has(taxonomyParent[code])).forEach(add);
    codes.forEach(add);
    return ordered;
  }
  function categoryDepth(code){
    let parent=taxonomyParent[code];
    const visited=new Set([code]);
    while(parent&&taxonomyParent[parent]&&!visited.has(parent)){
      visited.add(parent);
      parent=taxonomyParent[parent];
    }
    return visited.size-1;
  }
  function applyCategoryTag(tag,source,destination){
    const tags=taskTags(tag);
    if(!tags.includes(source))return tag;
    return [...new Set(tags.map(code=>code===source?destination:code).filter(Boolean))].join(' · ');
  }
  const categorySources=[
    {id:SPREADSHEET_ID,tab:spreadsheetTab(TASK_RANGE,"'Tasks'"),headers:['Task ID','Task','Activity Tag'],column:'C',index:2,task:true},
    {id:BOARD_SHEET_ID,tab:spreadsheetTab(BOARD_RANGE,"'Program Board'"),headers:['Code','Name','Domain'],column:'A',index:0,task:false}
  ];
  async function scanCategoryReferences(config,source,destination){
      const rows=await categoryRows(config.id,config.tab,'A1:C',config.headers);
      const items=rows.slice(1).flatMap((row,index)=>{
        const original=row[config.index]||'';
        const value=config.task?applyCategoryTag(original,source,destination):
          original===source?destination:original;
        return value===original?[]:[{
          row:index+2,original,value,identity:config.task?[row[0]]:row.slice(1,3)
        }];
      });
      return {...config,items};
  }
  async function categoryReferences(source,destination){
    return Promise.all(categorySources.map(config=>scanCategoryReferences(config,source,destination)));
  }
  async function categoryBatchValues(id,data){
    if(data.length)await categoryRequest(id,'/values:batchUpdate',{valueInputOption:'RAW',data});
  }
  function categoryCell(tab,column,row,value){
    return {range:categoryRange(tab,column+row),values:[[value]]};
  }
  function categoryDestination(categories,source,code){
    const target=categories.find(category=>category.code===code);
    if(!target||target.domain!==source.domain||!target.parent||target.code===source.code)return null;
    let ancestor=target.parent;
    while(ancestor){
      if(ancestor===source.code)return null;
      ancestor=categories.find(category=>category.code===ancestor)?.parent;
    }
    return target;
  }
  async function taxonomySheetId(){
    const result=await categoryRequest(TAXONOMY_SHEET_ID,'?fields=sheets.properties');
    const sheet=result.sheets?.find(item=>item.properties?.title==='Taxonomy');
    if(!sheet)throw new Error('The Taxonomy tab is unavailable.');
    return sheet.properties.sheetId;
  }
  function categoryStructure(id,requests){
    return categoryRequest(id,':batchUpdate',{requests});
  }
  function categoryFingerprint(categories){
    return JSON.stringify(categories.map(({code,label,parent,domain,row})=>[code,label,parent,domain,row]));
  }
  async function confirmCategoryStructure(categories){
    if(categoryFingerprint(await readCategories())!==categoryFingerprint(categories)){
      throw new Error('RG Taxonomy changed in Sheets. Reopen the category and try again.');
    }
  }
  function categoryRoot(code,parents){
    const visited=new Set();
    while(parents[code]&&!visited.has(code)){
      visited.add(code);
      code=parents[code];
    }
    return code;
  }
  function categoryDropParent(source,target,position,parents){
    const original=parents[source];
    const destination=position==='inside'?target:parents[target];
    if(!original||!destination||source===target||!Object.hasOwn(parents,destination))return null;
    const root=categoryRoot(destination,parents);
    if((root==='P')!==(categoryRoot(source,parents)==='P'))return null;
    const seen=new Set();
    for(let parent=destination;parent&&!seen.has(parent);parent=parents[parent]){
      if(parent===source)return null;
      seen.add(parent);
    }
    if(destination!==original&&destination!==root&&parents[destination]!==root)return null;
    return destination;
  }
  async function moveCategory(sourceCode,targetCode,position){
    const categories=await readCategories();
    const parents=Object.fromEntries(categories.map(category=>[category.code,category.parent]));
    const source=categories.find(category=>category.code===sourceCode);
    const target=categories.find(category=>category.code===targetCode);
    const parent=source&&target&&categoryDropParent(sourceCode,targetCode,position,parents);
    if(!parent)throw new Error('This category cannot be moved there.');
    const siblings=categories.filter(category=>category.parent===parent&&category.code!==sourceCode);
    const order=siblings.map(category=>category.code);
    const inside=position==='inside';
    const insertion=inside?siblings.length:order.indexOf(targetCode)+(position==='after'?1:0);
    order.splice(insertion,0,sourceCode);
    const anchor=inside?(siblings.at(-1)||target):target;
    const destinationIndex=anchor.row-1+(inside||position==='after'?1:0);
    const sheetId=await taxonomySheetId();
    await confirmCategoryStructure(categories);
    const requests=[];
    if(parent!==source.parent){
      requests.push({updateCells:{start:{sheetId,rowIndex:source.row-1,columnIndex:2},
        rows:[{values:[{userEnteredValue:{stringValue:parent}}]}],fields:'userEnteredValue'}});
    }
    if(destinationIndex!==source.row-1&&destinationIndex!==source.row){
      requests.push({moveDimension:{source:{sheetId,dimension:'ROWS',startIndex:source.row-1,endIndex:source.row},destinationIndex}});
    }
    if(!requests.length)return categories;
    await categoryStructure(TAXONOMY_SHEET_ID,requests);
    const saved=await readCategories();
    const savedOrder=saved.filter(category=>category.parent===parent).map(category=>category.code);
    if(JSON.stringify(savedOrder)!==JSON.stringify(order)){
      throw new Error('The move could not be verified. Refresh Categories to check its location.');
    }
    return saved;
  }
  async function renameCategory(original,label){
    const categories=await readCategories();
    const source=categories.find(category=>category.code===original.code);
    if(!source)throw new Error('This category no longer exists.');
    if(source.label!==original.label)throw new Error('This name changed in Sheets. Reopen the category before renaming it.');
    if(label===source.label)return;
    if(categories.some(category=>category.code!==source.code&&category.parent===source.parent&&
      category.label.toLowerCase()===label.toLowerCase())){
      throw new Error('A category under this parent already has that name.');
    }
    await confirmCategoryStructure(categories);
    await categoryBatchValues(TAXONOMY_SHEET_ID,[categoryCell(taxonomySheet,'B',source.row,label)]);
    const saved=await readCategories();
    if(saved.find(category=>category.code===source.code)?.label!==label){
      throw new Error('The rename could not be verified. Refresh Categories to check the saved name.');
    }
    cacheCategories(saved);
  }
  function sameCategoryReferences(a,b){
    return JSON.stringify(a.map(source=>source.items))===JSON.stringify(b.map(source=>source.items));
  }
  async function migrateCategoryReferences(source,destination,confirmed){
    const references=await categoryReferences(source,destination);
    if(!sameCategoryReferences(references,confirmed)){
      throw new Error('Category assignments changed. Review the updated counts before confirming again.');
    }
    for(const reference of references){
      if(!reference.items.length)continue;
      const sheet=await scanCategoryReferences(reference,source,destination);
      if(!sameCategoryReferences([sheet],[reference])){
        throw new Error('Category assignments changed during the save. Review the remaining items before retrying.');
      }
      await categoryBatchValues(sheet.id,sheet.items.map(item=>categoryCell(sheet.tab,sheet.column,item.row,item.value)));
      const saved=await categoryRows(sheet.id,sheet.tab,'A1:C',sheet.headers);
      const verified=sheet.items.every(item=>saved.slice(1).some(row=>
        (row[sheet.index]||'')===item.value&&
        JSON.stringify(sheet.task?[row[0]]:row.slice(1,3))===JSON.stringify(item.identity)));
      if(!verified)throw new Error('Some moves could not be verified. The source category is still available for review.');
    }
    const remaining=await categoryReferences(source,destination);
    if(remaining.some(sheet=>sheet.items.length)){
      throw new Error('Some assignments still use the source category. Review the remaining items before retrying.');
    }
  }
  async function removeCategory(sourceCode,destinationCode,confirmedCategories,confirmedReferences){
    const source=confirmedCategories.find(category=>category.code===sourceCode);
    if(!source?.parent)throw new Error('Work and Personal are root categories.');
    const destination=destinationCode?categoryDestination(confirmedCategories,source,destinationCode):null;
    if(destinationCode&&!destination)throw new Error('Choose another category within the same Work or Personal domain.');
    const sheetId=await taxonomySheetId();
    await confirmCategoryStructure(confirmedCategories);
    await migrateCategoryReferences(sourceCode,destinationCode,confirmedReferences);
    await confirmCategoryStructure(confirmedCategories);
    const children=confirmedCategories.filter(category=>category.parent===sourceCode);
    const parent=destination?.code||source.parent;
    const requests=children.map(category=>({
      updateCells:{start:{sheetId,rowIndex:category.row-1,columnIndex:2},
        rows:[{values:[{userEnteredValue:{stringValue:parent}}]}],fields:'userEnteredValue'}
    }));
    requests.push({deleteDimension:{range:{sheetId,dimension:'ROWS',startIndex:source.row-1,endIndex:source.row}}});
    await categoryStructure(TAXONOMY_SHEET_ID,requests);
    const saved=await readCategories();
    if(saved.some(category=>category.code===sourceCode)||
      children.some(child=>saved.find(category=>category.code===child.code)?.parent!==parent)){
      throw new Error('The category change could not be verified. Refresh Categories to check the saved hierarchy.');
    }
    cacheCategories(saved);
  }

  const CRM_PROJECT = 'CRM & Outreach';
  const isCrmTag = tag => /^(?:W\.1\.1|W\.3)(?:\.|$)/.test(tag)||shortProjectName(tag)===CRM_PROJECT;
  function shortProjectName(title){
    const short=title.replace(/\bswimmable (?:san francisco|sf) bay\b/gi,'SSFB');
    return /^(?:SSFB\s*[-–—]+\s*Outreach & Campaign|Outreach|CRM & Outreach)$/i.test(short)?CRM_PROJECT:short;
  }
  const taskTags = tag => String(tag||'').split(/[·/]/).map(part=>part.trim()).filter(Boolean);
  function taxonomyLabel(tag){
    return byRoot.get(tag)?.[1]||taxonomy[tag]||(isTaxonomyCode(tag)?'':tag);
  }
  function topLevelCategory(tag){
    const visited=new Set([tag]);
    let parent=taxonomyParent[tag];
    while(parent&&taxonomyParent[parent]&&!visited.has(parent)){
      tag=parent;
      visited.add(tag);
      parent=taxonomyParent[tag];
    }
    return tag;
  }
  function getCategoryLabel(tag){
    const tags=taskTags(tag);
    const primary=tags.find(isTaxonomyCode)||tags[0]||'';
    return taxonomyLabel(topLevelCategory(primary))||'Uncategorized';
  }
  function labelTag(tag){return [...new Set(taskTags(tag).map(taxonomyLabel).filter(Boolean))].join(' · ');}

  async function fetchBoard(){
    if(!BOARD_SHEET_ID||!accessToken||!navigator.onLine)return;
    try{const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${BOARD_SHEET_ID}/values/${BOARD_RANGE}`,{headers:{Authorization:`Bearer ${accessToken}`}});if(!res.ok)throw new Error('HTTP '+res.status);const data=await res.json();board=(data.values||[]).slice(1).map(r=>({code:r[0]||'',name:r[1]||'',domain:r[2]||'',stage:r[3]||'',priority:r[4]||'Medium',nextUp:r[5]||'',notes:r[6]||'',milestoneDate:r[7]||'',updated:r[8]||'',show:(r[9]||'').toString().toUpperCase()!=='FALSE'})).filter(p=>p.code||p.name);localStorage.setItem(BOARD_CACHE_KEY,JSON.stringify(board));}catch(e){const raw=localStorage.getItem(BOARD_CACHE_KEY);board=raw?JSON.parse(raw):[];}
  }

  function loadRecurringCache(){try{return JSON.parse(localStorage.getItem(RECURRING_CACHE_KEY)||'[]');}catch(_){return[];}}
  function saveRecurringCache(){localStorage.setItem(RECURRING_CACHE_KEY,JSON.stringify(recurringCompletions));}
  async function fetchRecurringCompletions(){
    if(!accessToken||!navigator.onLine){recurringCompletions=loadRecurringCache();return;}
    try{
      const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${encodeURIComponent(RECURRING_RANGE)}`,{headers:{Authorization:`Bearer ${accessToken}`}});
      if(!res.ok)throw new Error('HTTP '+res.status);
      const data=await res.json();
      recurringCompletions=(data.values||[]).slice(1).map((r,i)=>({row:i+2,id:r[0]||'',date:normalizeDue(r[1])})).filter(x=>x.id&&x.date);
      saveRecurringCache();
    }catch(_){recurringCompletions=loadRecurringCache();}
  }

  function localDateStr(d=new Date()){return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;}
  function weekBounds(){const now=new Date();now.setHours(12,0,0,0);const day=(now.getDay()+6)%7;const start=new Date(now);start.setDate(now.getDate()-day);const end=new Date(start);end.setDate(start.getDate()+6);return [localDateStr(start),localDateStr(end)];}
  const ui=id=>document.getElementById(id);
  const weekdays=['Sunday','Monday','Tuesday','Wednesday','Thursday','Friday','Saturday'];
  const ordinal=['','first','second','third','fourth','last'];
  const parseDate=s=>new Date(s+'T12:00:00');
  const plusDay=s=>{const d=parseDate(s);d.setDate(d.getDate()+1);return localDateStr(d);};
  const readable=s=>s?parseDate(s).toLocaleDateString('en-US',{weekday:'short',month:'short',day:'numeric',year:'numeric'}):'';
  function schedule(rule=''){
    const [base='',start='',from='',to='']=String(rule||'').split('|');
    const [type,n,w]=base.split(':');
    return {base,type,n:Number(n),w:Number(w),start,from,to};
  }
  const fixed=t=>/^(Weekly|MonthDay|MonthWeek):/.test(t.recurrence||'');
  function describe(rule){
    const {type,n,w,base}=schedule(rule);
    if(type==='Weekly')return 'Weekly on '+weekdays[n];
    if(type==='MonthDay')return 'Monthly on day '+n;
    if(type==='MonthWeek')return 'Monthly on the '+ordinal[n]+' '+weekdays[w];
    return base;
  }
  function nominal(r,start){
    const d=parseDate(start);
    for(let i=0;i<400;i++,d.setDate(d.getDate()+1)){
      const num=d.getDate(),day=d.getDay();
      if(r.type==='Weekly'&&day===r.n||r.type==='MonthDay'&&num===r.n||
        r.type==='MonthWeek'&&day===r.w&&(r.n===5?new Date(d.getFullYear(),d.getMonth(),num+7).getMonth()!==d.getMonth():Math.ceil(num/7)===r.n)||
        /^daily$/i.test(r.type)||/^weekdays$/i.test(r.type)&&day>0&&day<6)return localDateStr(d);
    }
    return '';
  }
  function nextEvent(task,today=todayStr()){
    const r=schedule(task.recurrence);
    if(!r.base||recurringQuota(task))return null;
    if(/^Daily$|^Weekdays$/i.test(r.type)){
      let day=today;
      for(let i=0;i<16;i++,day=plusDay(day)){
        if(day===r.from&&r.to!==day||recurringCompletions.some(x=>x.id===task.id&&x.date===day))continue;
        if(day===r.to||nominal(r,day)===day)return {key:day===r.to?r.from:day,date:day};
      }
      return null;
    }
    let floor=r.start||'';
    const history=recurringCompletions.filter(x=>x.id===task.id&&x.date>=floor&&x.date<=today).map(x=>x.date).sort();
    function find(day){
      const first=floor>day?floor:day;
      const date=nominal(r,first);
      if(!date)return null;
      if(r.from&&r.to&&floor<=r.from&&day<=r.to&&date>=r.from)return {key:r.from,date:r.to};
      if(date===r.from){const next=nominal(r,plusDay(date));return {key:next,date:next};}
      return {key:date,date};
    }
    for(const day of new Set(history)){
      const hit=find(day);
      if(hit)floor=plusDay(hit.key);
    }
    return find(today);
  }
  let repeatTask={},initialRule='';
  function selectChoices(id,list,empty){
    const el=ui(id);
    el.replaceChildren(...(empty?[new Option(empty,'')]:[]),...list.map(([value,label])=>new Option(label,value)));
  }
  function chosenBase(){
    const type=ui('repeat').value;
    if(type==='quota')return ui('quota').value+'x/week';
    if(type==='Weekly')return 'Weekly:'+ui('weekday').value;
    if(type==='MonthDay')return 'MonthDay:'+ui('monthday').value;
    if(type==='MonthWeek')return 'MonthWeek:'+ui('ordinal').value+':'+ui('weekday').value;
    return type;
  }
  function ruleValue(override=true){
    const base=chosenBase();
    if(!base)return '';
    const unchanged=base===initialRule;
    let rule=unchanged?repeatTask.recurrence:base;
    if(!unchanged&&fixed({recurrence:base})){
      const due=ui('task-modal-due').value;
      rule+='|'+(due>todayStr()?due:todayStr());
    }
    if(override&&ui('single-date').value&&!ui('single-wrap').hidden){
      const r=schedule(rule),event=nextEvent({...repeatTask,recurrence:rule});
      const target=ui('single-date').value;
      if(event&&target!==event.date){
        const next=nominal(r,plusDay(event.key));
        if(/^daily$|^weekdays$/i.test(base)){
          if(target<todayStr())throw Error('Choose today or a later date.');
          return target===event.key?base:[base,'',event.key,target].join('|');
        }
        if(target<todayStr()||target>=next)throw Error('Choose a date from today through the day before '+readable(next)+'.');
        rule=[base,r.start,event.key,target].join('|');
      }
    }
    return rule;
  }
  function updateRepeat(){
    const type=ui('repeat').value;
    for(const [id,visible] of Object.entries({quota:type==='quota',weekday:['Weekly','MonthWeek'].includes(type),monthday:type==='MonthDay',ordinal:type==='MonthWeek'}))ui(id).hidden=!visible;
    const rule=ruleValue(false);
    const isFixed=fixed({recurrence:rule});
    ui('single-wrap').hidden=!type||type==='quota'||addingTask||initialRule!==chosenBase();
    ui('due-wrap').hidden=!!type&&(!isFixed||!addingTask&&initialRule===chosenBase());
    ui('due-caption').textContent=type?'Start on or after':'Due date';
    try{
      const item={...repeatTask,recurrence:ruleValue()};
      const next=nextEvent(item);
      ui('repeat-info').textContent=type==='quota'?'Any days · One per day · Resets Monday':next?'Next · '+readable(next.date)+(type==='MonthDay'&&Number(ui('monthday').value)>28?' · Shorter months skip this date':'')+(/^(Daily|Weekdays)\|/.test(item.recurrence)?' · Same-day occurrences count once':''):'';
    }catch(e){ui('repeat-info').textContent=e.message;}
  }
  function fillRepeat(task){
    repeatTask=task;
    const r=schedule(task.recurrence),q=recurringQuota(task);
    ui('repeat').value=q?'quota':/^daily$/i.test(r.type)?'Daily':/^weekdays$/i.test(r.type)?'Weekdays':r.type;
    ui('quota').value=q||2;
    ui('monthday').value=r.type==='MonthDay'?r.n:1;
    ui('ordinal').value=r.type==='MonthWeek'?r.n:1;
    ui('weekday').value=r.type==='Weekly'?r.n:r.type==='MonthWeek'?r.w:1;
    ui('single-date').value='';ui('single-date').min=todayStr();
    initialRule=chosenBase();
    updateRepeat();
  }
  const workstreams=['Crane Cove','SF Swims','Shoreline Community Partners','Swimmable Cities','Waterfront Governance','Pools','Org Setup'];
  const partnerList=['Port of SF','YGSF','SF Rec & Park','SF Planning','BCDC','Coastal Quest','Swimmable Cities','Dolphin Club','Advisors'];
  const tagNames=value=>[...new Set(String(value||'').split(';').map(s=>s.trim()).filter(Boolean))];
  const tagFields=[['O','streams'],['P','partners'],['Q','mainStream']];
  const tagHeaders=['Project / Workstream','Partners','Primary Workstream'];
  const tagsReady=row=>tagHeaders.every((h,i)=>row?.[14+i]===h);
  let picked={};
  function paintTags(){
    const ssfb=taskPrimarySelect().value==='ssfb';
    ui('ssfb-fields').hidden=!ssfb;
    ui('secondary-title').textContent=ssfb?'Category':'Secondary category';
    for(const [key,list] of [['streams',workstreams],['partners',partnerList]]){
      selectChoices(key,list.filter(v=>!picked[key].includes(v)).map(v=>[v,v]),key==='streams'?'Add workstream…':'Add partner…');
      const box=ui(key+'-chips');box.replaceChildren();
      for(const name of picked[key]){
        const b=categoryNode(box,'button',name+' ×','chip '+key);
        b.type='button';b.setAttribute('aria-label','Remove '+name);
        b.onclick=()=>{picked[key]=picked[key].filter(x=>x!==name);paintTags();};
      }
    }
    if(!picked.streams.includes(picked.mainStream))picked.mainStream=picked.streams[0]||'';
    ui('primary-wrap').hidden=!picked.streams.length;
    selectChoices('mainStream',picked.streams.map(x=>[x,x]));
    ui('mainStream').value=picked.mainStream;
  }
  function setTags(task){
    picked={streams:tagNames(task.streams),partners:tagNames(task.partners),mainStream:task.mainStream||''};
    paintTags();
  }
  function metadata(){

    return {streams:picked.streams.join('; '),partners:picked.partners.join('; '),mainStream:picked.mainStream};
  }
  function tagMatch(t){
    const a=ui('stream-filter').value,b=ui('partner-filter').value;
    return (!a||tagNames(t.streams).includes(a))&&(!b||tagNames(t.partners).includes(b));
  }
  function chips(t){
    const badge=t.recurrence?'<span class="repeat-mark" title="Repeat">↻ '+escapeHtml(describe(t.recurrence))+'</span>':'';
    const labels=['streams','partners'].flatMap(k=>tagNames(t[k]).map(v=>'<span class="chip '+k+'" title="'+(k==='streams'?'Workstream':'Partner')+'">'+(k==='streams'&&v===t.mainStream?'★ ':'')+escapeHtml(v)+'</span>'));
    return badge||labels.length?'<div class="chips">'+badge+labels.join('')+'</div>':'';
  }
  function initExtras(){
    const pairs=a=>a.map((v,i)=>[i,v]);
    selectChoices('weekday',pairs(weekdays));
    selectChoices('ordinal',pairs(ordinal).slice(1));
    selectChoices('monthday',Array.from({length:31},(_,i)=>[i+1,i+1]));
    selectChoices('quota',Array.from({length:6},(_,i)=>[i+2,(i+2)+' times']));
    for(const id of ['repeat','weekday','quota','ordinal','monthday','single-date','task-modal-due'])ui(id).onchange=()=>{
      if(!['single-date','task-modal-due'].includes(id))ui('single-date').value='';
      updateRepeat();
    };
    for(const key of ['streams','partners'])ui(key).onchange=()=>{
      const v=ui(key).value;if(v&&!picked[key].includes(v))picked[key].push(v);paintTags();
    };
    ui('mainStream').onchange=()=>picked.mainStream=ui('mainStream').value;
    selectChoices('stream-filter',workstreams.map(x=>[x,x]),'All workstreams');
    selectChoices('partner-filter',partnerList.map(x=>[x,x]),'All partners');
    ui('stream-filter').onchange=ui('partner-filter').onchange=render;
    ui('reset-tags').onclick=()=>{ui('stream-filter').value=ui('partner-filter').value='';render();};
  }

  function recurringQuota(task){const m=String(task.recurrence||'').match(/^([2-7])x\/week$/i);return m?Number(m[1]):null;}
  function recurringCountThisWeek(task){const [start,end]=weekBounds();return new Set(recurringCompletions.filter(x=>x.id===task.id&&x.date>=start&&x.date<=end).map(x=>x.date)).size;}
  function recurringCompletedToday(task){const today=localDateStr();return recurringCompletions.some(x=>x.id===task.id&&x.date===today);}
  function recurringProgress(task){const q=recurringQuota(task);return q?`${recurringCountThisWeek(task)}/${q}`:'';}
  function recurringVisible(task){
    if(!task.recurrence)return true;
    if(task.done)return false;
    const todayDone=recurringCompletedToday(task);
    const rule=String(task.recurrence).trim();
    if(/^(Daily|Weekdays)\|/i.test(rule))return todayDone||nextEvent(task)?.date===todayStr();
    if(/^daily$/i.test(rule))return true;
    if(/^weekdays$/i.test(rule)){const d=new Date().getDay();return d>=1&&d<=5;}
    const quota=recurringQuota(task);
    if(quota)return todayDone||recurringCountThisWeek(task)<quota;
    return true;
  }
  const logging=new Set();
  async function setRecurringCompletion(task,complete){
    if(logging.has(task.id))return false;
    logging.add(task.id);
    try{return await logOccurrence(task,complete);}finally{logging.delete(task.id);}
  }
  async function logOccurrence(task,complete){
    if(!accessToken||!navigator.onLine){setStatus('Connect to Google to update recurring completion.');render();return;}
    const today=localDateStr();
    try{
      const readLog=async()=>{
        const res=await fetch(sheetsUrl(SPREADSHEET_ID)+'/values/'+encodeURIComponent(RECURRING_RANGE),{headers:categoryAuth()});
        if(!res.ok)throw Error('Could not check completion history.');
        const rows=(await res.json()).values||[];
        if(rows[0]?.[0]!=='Task ID'||rows[0]?.[1]!=='Date')throw Error('Check the completion log headers.');
        recurringCompletions=rows.slice(1).map((r,i)=>({row:i+2,id:r[0],date:normalizeDue(r[1])})).filter(x=>x.id&&x.date);
        return rows.length;
      };
      const end=await readLog();
      if(complete){
        if(recurringCompletedToday(task)){render();return;}
        await appendFromA(SPREADSHEET_ID,CFG.completionsTab,[task.id,today]);
      }else{
        const hit=recurringCompletions.find(x=>x.id===task.id&&x.date===today);
        if(!hit){render();return;}
        if(!hit.row)await fetchRecurringCompletions();
        const target=recurringCompletions.find(x=>x.id===task.id&&x.date===today);
        if(!target?.row)throw new Error('Could not locate today’s completion row');
        const clearRange=encodeURIComponent(`'Recurring Completions'!A${target.row}:B${target.row}`);
        const check=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${clearRange}`,{headers:{Authorization:`Bearer ${accessToken}`}});
        const live=check.ok?(await check.json()).values?.[0]:null;
        if(live?.[0]!==task.id||normalizeDue(live[1])!==today)throw new Error('Recurring completion changed.');
        const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${clearRange}:clear`,{method:'POST',headers:{Authorization:`Bearer ${accessToken}`,'Content-Type':'application/json'},body:'{}'});
        if(!res.ok){let detail='HTTP '+res.status;try{const b=await res.json();detail=b?.error?.message||detail;}catch(_){}throw new Error(detail);}
        recurringCompletions=recurringCompletions.filter(x=>!(x.id===task.id&&x.date===today));
      }
      await readLog();
      if(recurringCompletedToday(task)!==complete)throw Error('Completion could not be verified.');
      saveRecurringCache();render();setStatus(complete?'Recurring completion recorded.':'Recurring completion undone.');return true;
    }catch(e){setStatus('Recurring update failed: '+e.message);await fetchRecurringCompletions();render();}
  }

  async function readTaskRows(){
    const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${encodeURIComponent(TASK_RANGE)}`,{headers:{Authorization:`Bearer ${accessToken}`}});
    if(res.status===401)expireGoogleSession();
    if(!res.ok)throw new Error('HTTP '+res.status);
    return (await res.json()).values||[];
  }
  function loadTaskRows(rows){
    const withSource=hasSourceColumns(rows[0]?.slice(10,13));
    tasks=rows.slice(1).map((r,i)=>({row:i+2,id:r[0]||'',task:r[1]||'',tag:r[2]||'',due:r[3]||'',priority:r[4]||'',notes:r[5]||'',done:(r[6]||'').toString().toUpperCase()==='TRUE',todayFlag:(r[7]||'').toString().trim().toUpperCase(),note:r[8]||'',recurrence:r[9]||'',
      streams:r[14]||'',partners:r[15]||'',mainStream:r[16]||'',created:rows[0]?.[13]==='Date created'?r[13]||'':'',
      createdBy:withSource?r[10]||'':'',statusUpdates:withSource?r[11]||'':'',sourceUrl:withSource?r[12]||'':'',
    })).filter(t=>t.id);
    saveCache(tasks);
  }
  async function fetchTasks(){
    if(!accessToken||!navigator.onLine)return;setStatus('Syncing…');
    try{
      loadTaskRows(await readTaskRows());
      if(addingTask&&!pendingTask)refreshSecondaryOptions(taskSecondarySelect().value);
      setStatus('Synced '+new Date().toLocaleTimeString());
      render();flushQueue();promoteDueTasks();
    }catch(e){setStatus('Sync failed, showing cached data: '+e.message);tasks=loadCache();render();}
  }

  async function writeColumn(task,column,field,value){task[field]=value;saveCache(tasks);render();const cellValue=typeof value==='boolean'?(value?'TRUE':'FALSE'):value;if(accessToken&&navigator.onLine){try{const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${column}${task.row}?valueInputOption=RAW`,{method:'PUT',headers:{Authorization:`Bearer ${accessToken}`,'Content-Type':'application/json'},body:JSON.stringify({values:[[cellValue]]})});if(!res.ok)throw new Error('HTTP '+res.status);setStatus('Saved.');return 'saved';}catch(e){queueWrite(task.row,column,cellValue);setStatus('Offline or write failed — queued for later sync.');return 'queued';}}else{queueWrite(task.row,column,cellValue);setStatus('Offline — change queued, will sync when connected.');return 'queued';}}
  let lastAction=null,actionNumber=0,undoing=false,consumedAction=0;
  let undoTimer,undoUntil=0;
  function updateUndo(){
    const bar=document.getElementById('undo-bar');
    bar.hidden=activeTab==='categories'||!lastAction||Date.now()>=undoUntil;
    const show=document.getElementById('show-task');
    show.hidden=!!lastAction?.deleted;
    show.disabled=undoing||!!lastAction?.saving;
    document.getElementById('show-note').textContent='';
    const button=document.getElementById('undo-task');
    button.disabled=undoing||!!lastAction?.saving;
    button.textContent=undoing?'Undoing…':'↶ Undo';
    document.getElementById('undo-label').textContent=lastAction?.label||'';
  }
  function recordAction(number,task,label,restore){
    if(number<=consumedAction||(lastAction&&number<lastAction.number))return;
    clearTimeout(undoTimer);
    undoUntil=Date.now()+20000;
    undoTimer=setTimeout(()=>{if(lastAction?.number===number)updateUndo();},20000);
    lastAction={number,taskId:task.id,deleted:label==='Deleted',label:label+' · “'+task.task+'”',restore};
    updateUndo();
  }
  let locatedRow=null,locationTimer;
  function clearLocation(){
    clearTimeout(locationTimer);
    locatedRow?.classList.remove('task-located');
    locatedRow=null;
    document.getElementById('show-note').textContent='';
  }
  async function showLastTask(){
    if(!lastAction||lastAction.deleted||undoing||lastAction.saving)return;
    const {taskId,number}=lastAction;
    const task=tasks.find(t=>t.id===taskId);
    if(task&&priorityDrafts.has(taskId))await savePriorityDraft(task);
    if(lastAction?.number!==number)return;
    clearLocation();
    const row=priorityButtonFor(taskId)?.closest('.item');
    if(!row){
      const domain=document.getElementById('task-domain').value;
      document.getElementById('show-note').textContent=
        !task?'This task is no longer available.':
        activeTab==='board'||(activeTab==='today'&&!isToday(task))?'Switch to All Tasks to see this task.':
        !matchesTaskSection(task,domain)?'Choose All categories to see this task.':
        completed(task)&&!showCompleted?'Select Show completed to see this task.':'This task is outside the current view.';
      return;
    }
    locatedRow=row;
    row.classList.add('task-located');
    row.querySelector('.content').focus({preventScroll:true});
    const reduced=window.matchMedia('(prefers-reduced-motion: reduce)').matches;
    row.scrollIntoView({behavior:reduced?'instant':'smooth',block:'center',inline:'nearest'});
    locationTimer=setTimeout(clearLocation,3500);
  }
  function currentTask(id){
    const task=tasks.find(t=>t.id===id);
    if(!task)throw new Error('Task no longer available.');
    return task;
  }
  const isSuggested=task=>task.createdBy==='Grover'||task.createdBy==='Suggested';
  function acceptSuggestion(task,changes){
    if(isSuggested(task))changes.push(['K','createdBy','Grover (accepted)']);
  }
  async function editSuggestedToggle(task,change,label,number){
    const changes=[change];
    acceptSuggestion(task,changes);
    const commit=rememberFields(task,changes,label,number);
    try{
      await saveDetailFields(task,changes);
      commit();
      if(change[0]==='H'){setUnpinned(task,change[2]!=='TRUE'&&dueToday(task));render();}
    }catch(error){render();setStatus('Task update failed: '+error.message);}
  }
  function rememberFields(task,changes,label,number=++actionNumber){
    const id=task.id,day=todayStr(),off=unpinnedToday().has(id);
    const before=changes.map(([column,field])=>[column,field,task[field]??'']);
    const expected=changes.map(change=>[...change]);
    return ()=>recordAction(number,task,label,async()=>{
      const current=currentTask(id);
      if(expected.some(([,field,value])=>(current[field]??'')!==value))throw new Error('Task changed since this action.');
      if(before.length)await saveDetailFields(current,before);
      if(day===todayStr()&&(label==='Rescheduled'||before.some(([col])=>col==='D'||col==='H')))setUnpinned(current,off);
      if(before.some(([col])=>col==='E'))rememberPriorityChoice(current);
    });
  }
  async function undoLast(){
    if(!lastAction||undoing||lastAction.saving||detailSaving||detailTask||addingTask)return;
    const action=lastAction;
    undoing=true;
    document.getElementById('tasks').inert=true;
    updateUndo();
    try{
      await action.restore();
      consumedAction=Math.max(consumedAction,action.number);
      if(lastAction===action)lastAction=null;
      render();
      setStatus('Undone · '+action.label);
    }catch(error){setStatus('Could not undo. '+error.message);}
    finally{
      undoing=false;
      document.getElementById('tasks').inert=false;
      updateUndo();
    }
  }
  async function toggleDone(task,value){
    const number=++actionNumber,id=task.id,previous=completed(task),day=todayStr();
    if(!task.recurrence&&isSuggested(task))return editSuggestedToggle(task,['G','done',value],value?'Completed':'Reopened',number);
    let saved;
    if(task.recurrence){
      if(!await setRecurringCompletion(task,value))return;
    }else saved=await writeColumn(task,'G','done',value);
    recordAction(number,task,value?'Completed':'Reopened',async()=>{
      const current=currentTask(id);
      if(completed(current)!==value)throw new Error('Completion changed.');
      if(current.recurrence){
        if(day!==todayStr()||!await setRecurringCompletion(current,previous))throw new Error('Check today’s recurring completions.');
      }else if(saved==='saved')await saveDetailFields(current,[['G','done',previous]]);
      else await writeColumn(current,'G','done',previous);
    });
  }
  async function removeTask(added){
    if(!accessToken||!navigator.onLine)throw new Error('Connect to Google to remove a task.');
    const current=currentTask(added.id);
    if(current.row!==added.row||getQueue().some(item=>item.row===current.row))throw new Error('Sync this task first.');
    const url='https://sheets.googleapis.com/v4/spreadsheets/'+SPREADSHEET_ID+'/values/'+encodeURIComponent("'Tasks'!A"+current.row+':Q'+current.row);
    const headers={Authorization:'Bearer '+accessToken,'Content-Type':'application/json'};
    const read=async()=>{
      const response=await fetch(url+'?valueRenderOption=FORMULA',{headers});
      if(!response.ok)throw new Error('Cannot verify the task.');
      return (await response.json()).values?.[0]||[];
    };
    const row=await read();
    if(row.some(v=>typeof v==='string'&&v.startsWith('=')))throw new Error('This row contains formulas and was kept.');
    const expected=[added.id,added.task,added.tag,added.due,added.priority,added.notes,added.done,added.todayFlag,added.note,added.recurrence,added.createdBy,added.statusUpdates,added.sourceUrl,added.created,added.streams,added.partners,added.mainStream];
    if(expected.some((v,i)=>[6,7].includes(i)?String(row[i]??(i===6?'FALSE':'')).toUpperCase()!==String(v).toUpperCase():String(row[i]??'')!==String(v??'')))throw new Error('The task has changed. It was kept.');
    const result=await fetch(url+':clear',{headers,method:'POST',body:'{}'});
    if(!result.ok||(await read()).some(v=>v!==''))throw new Error('Could not verify task removal.');
    tasks=tasks.filter(t=>t.id!==added.id);
    saveCache(tasks);
    return async()=>{
      const rows=await readTaskRows();
      if(rows.some(entry=>entry[0]===added.id)||(await read()).some(v=>v!==''))throw new Error('The original task ID or row is now in use.');
      const response=await fetch(url+'?valueInputOption=RAW',{method:'PUT',headers,body:JSON.stringify({values:[row]})});
      if(!response.ok||JSON.stringify(await read())!==JSON.stringify(row))throw new Error('Could not verify the restored task.');
      loadTaskRows(await readTaskRows());
    };
  }


  const unpinnedKey=PREFIX+'_unpinned_today';
  function unpinnedToday(){
    const saved=JSON.parse(localStorage.getItem(unpinnedKey)||'{}');
    return new Set(saved.date===todayStr()?saved.ids:[]);
  }
  function setUnpinned(task,off){
    const ids=unpinnedToday();
    if(off)ids.add(task.id);else ids.delete(task.id);
    localStorage.setItem(unpinnedKey,JSON.stringify({date:todayStr(),ids:[...ids]}));
  }
  async function toggleTodayShared(task,v){
    if(dateWrites.has(task.id))return;
    const number=++actionNumber,previous=task.todayFlag,off=unpinnedToday().has(task.id),day=todayStr();
    if(isSuggested(task))return editSuggestedToggle(task,['H','todayFlag',v?'TRUE':'FALSE'],v?'Pinned to Today':'Unpinned from Today',number);
    setUnpinned(task,!v&&dueToday(task));
    const saved=await writeColumn(task,'H','todayFlag',v?'TRUE':'FALSE');
    recordAction(number,task,v?'Pinned to Today':'Unpinned from Today',async()=>{
      const current=currentTask(task.id);
      if(current.todayFlag!==(v?'TRUE':'FALSE'))throw new Error('Today pin changed.');
      if(saved==='saved')await saveDetailFields(current,[['H','todayFlag',previous]]);
      else await writeColumn(current,'H','todayFlag',previous);
      if(day===todayStr())setUnpinned(current,off);
    });
  }
  function todayStr(){return localDateStr();}
  function modalFeedback(message,error=false){
    const el=document.getElementById('task-modal-feedback');
    el.textContent=message;el.classList.toggle('error',error);
  }
  let detailSaving=false;
  function setDetailSaving(value){
    detailSaving=value;
    const locked=value||Boolean(addingTask&&pendingTask);
    document.getElementById('generate-suggestion').disabled=locked;
    document.getElementById('clear-status').disabled=locked;
    updateClearSuggestionButton();
    ['task-modal-close','task-details-cancel','task-details-save','task-delete','task-accept','task-complete'].forEach(id=>document.getElementById(id).disabled=value);
    document.querySelectorAll('#task-modal-edit input, #task-modal-edit select, #task-modal-edit textarea')
      .forEach(field=>field.disabled=locked);
    taskSecondarySelect().disabled=locked||!taskPrimarySelect().value;
    if(addingTask)document.getElementById('task-details-save').textContent='Save';
  }
  async function saveDetailFields(task,changes,automatic=false){
    if(!accessToken||!navigator.onLine)throw new Error('Connect to Google to save these changes. Your edits are still here.');
    const auth={Authorization:`Bearer ${accessToken}`};
    const base=`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values`;
    const cell=column=>`'Tasks'!${column}${task.row}`;
    if(changes.some(([column])=>column==='K'||column==='L'||column==='M')){
      const header=await fetch(`${base}/${encodeURIComponent("'Tasks'!K1:M1")}`,{headers:auth});
      if(!header.ok)throw new Error('Could not check the task source fields (HTTP '+header.status+').');
      if(!hasSourceColumns((await header.json()).values?.[0]))throw new Error('Source fields are not set up in the task sheet.');
    }
    if(changes.some(([c])=>['O','P','Q'].includes(c))){
      const header=await fetch(base+'/'+encodeURIComponent("'Tasks'!A1:Q1"),{headers:auth});
      if(!header.ok||!tagsReady((await header.json()).values?.[0]||[]))throw Error('Check the three SSFB tag columns before saving.');
    }
    const rowUrl=`${base}/${encodeURIComponent(`'Tasks'!A${task.row}:Q${task.row}`)}`;
    const read=await fetch(rowUrl,{headers:auth});
    if(!read.ok)throw new Error('Could not refresh the task (HTTP '+read.status+').');
    const current=(await read.json()).values?.[0]||[];
    if(current[0]!==task.id)throw new Error('Task list changed. Close this task, refresh the app and reopen it.');
    if(automatic&&(normalizeDue(current[3])!==todayStr()||String(current[6]).toUpperCase()==='TRUE'||current[9]))return;
    for(const [column,field] of changes){
      const index=column.charCodeAt(0)-65;
      const before=column==='G'?String(task[field]).toUpperCase():String(task[field]??'');
      const live=column==='G'?String(current[index]??'FALSE').toUpperCase():String(current[index]??'');
      if((column==='H'?live.toUpperCase():live)!==before)throw new Error('This task was updated elsewhere. Close, refresh and reopen it before saving.');
    }
    const response=await fetch(`${base}:batchUpdate`,{method:'POST',headers:{...auth,'Content-Type':'application/json'},body:JSON.stringify({valueInputOption:'RAW',data:changes.map(([column,,value])=>({range:cell(column),values:[[value]]}))})});
    if(!response.ok){let message='HTTP '+response.status;try{message=(await response.json()).error?.message||message;}catch(_){}throw new Error(message);}
    const verify=await fetch(rowUrl,{headers:auth});
    if(!verify.ok)throw new Error('Save sent, but verification failed. Refresh the app before retrying.');
    const saved=(await verify.json()).values?.[0]||[];
    if(saved[0]!==task.id||changes.some(([column,,value])=>(column==='G'?String(saved[6]).toUpperCase()!==String(value).toUpperCase():String(saved[column.charCodeAt(0)-65]??'')!==String(value??''))))throw new Error('Save could not be verified. Refresh the app before retrying.');
    changes.forEach(([,field,value])=>{task[field]=value;const latest=tasks.find(t=>t.id===task.id);if(latest)latest[field]=value;});
    saveCache(tasks);render();setStatus('Saved and verified.');
  }
  const overrideKey=PREFIX+'_due_priority_overrides';
  function overridesToday(){
    const saved=JSON.parse(localStorage.getItem(overrideKey)||'{}');
    return saved.date===todayStr()?saved.ids:[];
  }
  function rememberPriorityChoice(task){
    if(normalizeDue(task.due)!==todayStr())return;
    const ids=new Set(overridesToday());
    ids.add(task.id);
    localStorage.setItem(overrideKey,JSON.stringify({date:todayStr(),ids:[...ids]}));
  }
  function needsPromotion(task){
    return !task.done&&!task.recurrence&&normalizeDue(task.due)===todayStr()&&
      ['', 'Low'].includes(priorityValue(task));
  }
  async function promoteDueTasks(){
    if(!accessToken||!navigator.onLine)return;
    for(const task of tasks){
      if(!needsPromotion(task)||overridesToday().includes(task.id)||priorityWrites.has(task.id)||
        priorityDrafts.has(task.id)||dateWrites.has(task.id)||detailTask?.id===task.id)continue;
      priorityWrites.add(task.id);
      try{
        await saveDetailFields(task,[['E','priority','Medium']],true);
      }catch(error){
        setStatus('Due-today priority update failed: '+error.message);
        break;
      }finally{priorityWrites.delete(task.id);}
    }
  }
  let displayedDay=todayStr();
  function refreshDay(){
    if(displayedDay===todayStr())return;
    displayedDay=todayStr();
    render();
    if(accessToken&&navigator.onLine)fetchTasks();
  }
  function priorityButtonFor(taskId){
    return document.querySelector(`.priority-btn[data-task-id="${CSS.escape(taskId)}"]`);
  }
  function cycleTaskPriority(task,button){
    if(detailSaving||priorityWrites.has(task.id)||dateWrites.has(task.id))return;
    const draft=priorityDrafts.get(task.id);
    const next=NEXT_PRIORITY[draft?.priority??priorityValue(task)];
    clearTimeout(draft?.timer);
    const number=++actionNumber;
    if(next===priorityValue(task)){
      priorityDrafts.delete(task.id);
      if(lastAction?.number===draft?.number){lastAction=null;updateUndo();}
    }else{
      priorityDrafts.set(task.id,{number,priority:next,timer:setTimeout(()=>savePriorityDraft(task),PRIORITY_SETTLE_MS)});
      recordAction(number,task,'Priority changed',()=>{
        clearTimeout(priorityDrafts.get(task.id)?.timer);
        priorityDrafts.delete(task.id);
      });
    }
    updatePriorityButton(button,task);
  }
  async function savePriorityDraft(task){
    const draft=priorityDrafts.get(task.id);
    if(!draft||priorityWrites.has(task.id))return;
    clearTimeout(draft.timer);
    if(detailSaving){
      draft.timer=setTimeout(()=>savePriorityDraft(task),PRIORITY_SETTLE_MS);
      return;
    }
    task=tasks.find(item=>item.id===task.id)||task;
    const nextPriority=draft.priority;
    const button=priorityButtonFor(task.id);
    if(nextPriority===priorityValue(task)){
      priorityDrafts.delete(task.id);
      return;
    }
    const hadFocus=button&&document.activeElement===button;
    priorityWrites.add(task.id);
    if(lastAction?.number===draft.number){lastAction.saving=true;updateUndo();}
    button?.setAttribute('aria-busy','true');
    setStatus('Saving priority…');
    try{
      const changes=[['E','priority',nextPriority]];
      acceptSuggestion(task,changes);
      const commit=rememberFields(task,changes,'Priority changed',draft.number);
      await saveDetailFields(task,changes);
      commit();
      rememberPriorityChoice(task);
      setStatus(nextPriority?'Priority changed to '+nextPriority+'.':'Priority cleared.');
    }catch(error){
      if(lastAction?.number===draft.number){lastAction=null;updateUndo();}
      setStatus(accessToken&&navigator.onLine?'Priority update failed: '+error.message:'Connect to Google to change priority.');
    }finally{
      priorityWrites.delete(task.id);
      priorityDrafts.delete(task.id);
      const currentButton=priorityButtonFor(task.id);
      currentButton?.removeAttribute('aria-busy');
      if(currentButton)updatePriorityButton(currentButton,task);
      if(hadFocus&&document.activeElement===document.body){
        currentButton?.focus();
      }
    }
  }

  async function flushQueue(){const q=getQueue();if(!q.length||!accessToken||!navigator.onLine)return;setStatus(`Syncing ${q.length} queued change(s)…`);for(const item of q){try{const res=await fetch(`https://sheets.googleapis.com/v4/spreadsheets/${SPREADSHEET_ID}/values/${item.column}${item.row}?valueInputOption=RAW`,{method:'PUT',headers:{Authorization:`Bearer ${accessToken}`,'Content-Type':'application/json'},body:JSON.stringify({values:[[item.value]]})});if(!res.ok)throw new Error('HTTP '+res.status);}catch(e){setStatus('Some queued changes failed to sync — will retry next time.');return;}}clearQueue();setStatus('All queued changes synced.');}

  function normalizeDue(due){if(!due)return'';if(/^\d{4}-\d{2}-\d{2}$/.test(due))return due;const m=due.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);return m?`${m[3]}-${m[1].padStart(2,'0')}-${m[2].padStart(2,'0')}`:'';}
  function isOverdue(t){if(t.recurrence)return false;const norm=normalizeDue(t.due);return !t.done&&!!norm&&norm<todayStr();}
  function dueToday(t){return !t.recurrence&&normalizeDue(t.due)===todayStr();}
  function isToday(t){if(fixed(t))return !completed(t)&&(t.todayFlag==='TRUE'||nextEvent(t)?.date===todayStr());return t.todayFlag==='TRUE'||(CFG.dueDateImpliesToday!==false&&dueToday(t)&&!unpinnedToday().has(t.id));}

  let taskCategoryDraft=null;
  const taskPrimarySelect=()=>document.getElementById('task-modal-category');
  const taskSecondarySelect=()=>document.getElementById('task-modal-secondary');
  function taskCategoryOption(value,label){
    const option=document.createElement('option');
    option.value=value;
    option.textContent=label;
    return option;
  }
  function taskCategorySelection(task){
    const original=String(task.tag||'');
    const codes=assignedCodes(task);
    const primary=byRoot.get(rootFor(codes[0]))?.[0]||'';
    const secondary=codes.find(code=>taxonomyParent[code])||'';
    return {original,primary,secondary};
  }
  function taskSecondaryChoices(primary){
    return taxonomyOrder().filter(code=>taxonomyParent[code]&&byRoot.get(rootFor(code))?.[0]===primary);
  }
  function refreshSecondaryOptions(value=''){
    const primary=taskPrimarySelect().value;
    const select=taskSecondarySelect();
    const codes=primary?taskSecondaryChoices(primary):[];
    if(value&&!codes.includes(value))codes.push(value);
    select.replaceChildren(taskCategoryOption('',primary?'None':'Choose a primary category first'),
      ...codes.map(code=>taskCategoryOption(code,categoryPath(code).slice(1).map(taxonomyLabel).join(' › ')||taxonomyLabel(code))));
    select.value=value;
    select.disabled=!primary||detailSaving||Boolean(addingTask&&pendingTask);
  }
  function categoryOptions(task){
    const draft=taskCategorySelection(task);
    taskCategoryDraft=draft;
    const primary=taskPrimarySelect();
    primary.replaceChildren(taskCategoryOption('','No category'),
      ...orderedSections().map(([value,label])=>taskCategoryOption(value,label)));
    primary.value=draft.primary;
    refreshSecondaryOptions(draft.secondary);
  }
  function readTaskCategory(){
    const primary=taskPrimarySelect().value;
    const secondary=taskSecondarySelect().value;
    if(taskCategoryDraft?.primary===primary&&taskCategoryDraft.secondary===secondary){
      return taskCategoryDraft.original;
    }
    return secondary||TASK_SECTIONS.find(([section])=>section===primary)?.[2]||'';
  }
  // Preserve the sheet's original text and ordering, including same-day entries.
  function noteHistory(value){
    const raw=fieldText(value);
    const boundary=/(?:^|\n+|(?<=[.!?]) +)(?=(?:Completed )?\d{4}-\d{2}-\d{2}\b)/g;
    const entries=[];
    let start=0,separator='';
    function add(end){
      const text=raw.slice(start,end);
      if(!text)return;
      const date=text.match(/^(?:Completed )?(\d{4}-\d{2}-\d{2})\b/)?.[1]||'';
      entries.push({text,date,separator,index:entries.length});
    }
    for(const match of raw.matchAll(boundary)){
      add(match.index);
      separator=match[0];
      start=match.index+separator.length;
    }
    add(raw.length);
    return entries.sort((a,b)=>b.date.localeCompare(a.date)||b.index-a.index);
  }
  let noteFields=[];
  function readNoteHistory(){
    if(!noteFields.length)return document.getElementById('task-modal-notes').value;
    if(noteFields.every(entry=>entry.input.value===entry.text))return fieldText(detailTask.notes);
    const original=noteFields.slice().sort((a,b)=>a.index-b.index);
    let result='';
    for(const entry of original){
      const text=entry.input.value;
      if(!text.trim()||(entry.isNew&&text.trim()===entry.initial))continue;
      const separator=entry.separator.includes('\n')||text===entry.text?entry.separator:'\n';
      result+=(result?separator||'\n':'')+text;
    }
    return result;
  }
  function historyInput(text,label){
    const input=document.createElement('textarea');
    input.setAttribute('aria-label',label);
    input.value=text;
    input.rows=Math.min(10,Math.max(3,Math.ceil(text.length/55)+1));
    return input;
  }
  function addNoteUpdate(){
    if(detailSaving||!detailTask||!noteFields.length)return;
    const history=document.getElementById('notes-history');
    const newest=noteFields[0],input=newest.input;
    if(input.value.trim()===todayStr()+':'){input.focus();return;}
    newest.input=historyInput(input.value,'Earlier note');
    history.prepend(newest.input);
    input.value=todayStr()+': ';
    noteFields.unshift({input,isNew:true,initial:input.value.trim(),index:noteFields.length,separator:'\n\n',text:''});
    input.focus();
    input.setSelectionRange(input.value.length,input.value.length);
  }
  function renderNotesReader(notes){
    const reader=document.getElementById('task-notes-reader');
    reader.replaceChildren();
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
  function editNotesInPlace(){
    if(detailSaving)return;
    document.getElementById('task-notes-reader').hidden=true;
    const notes=document.getElementById('task-modal-notes');
    notes.hidden=false;
    document.getElementById('notes-history').hidden=false;
    document.getElementById('new-note-update').hidden=false;
    document.getElementById('notes-summary').textContent='Newest first';
    notes.focus();
    notes.setSelectionRange(0,0);
    notes.scrollTop=0;
  }
  function sourceHref(value){
    try{
      if(!/^https?:\/\//i.test(value)||/\s/.test(value))return '';
      const url=new URL(value);
      return url.username||url.password?'':url.href;
    }catch{return '';}
  }
  const fieldText = value => String(value||'').replace(/\r\n?/g,'\n');
  function sourceList(text){
    return [...new Set(fieldText(text).split('\n').map(line=>line.trim()).filter(sourceHref))];
  }
  function splitNoteLinks(text){
    const links=[];
    const clean=fieldText(text).replace(/\[([^\]\n]+)\]\((https?:\/\/[^\s)]+)\)/gi,(_,label,url)=>{
      if(!sourceHref(url))return _;
      links.push(url);
      return label;
    }).replace(/https?:\/\/[^\s<>"“”]+/gi,raw=>{
      let url=raw.replace(/[.,;:!?\]’']+$/,'');
      while(url.endsWith(')')&&url.split(')').length>url.split('(').length)url=url.slice(0,-1);
      if(!sourceHref(url))return raw;
      links.push(url);
      return raw.slice(url.length);
    });
    return {links,notes:links.length?clean.split('\n').map(line=>line.replace(/[ \t]+([.,;!?])/g,'$1').replace(/\s*\(\s*\)/g,'').replace(/\s+$/,'').replace(/^(?:\d{4}-\d\d-\d\d:\s*)?(?:Sources?\s*:\s*)?[.,;]*$/i,'')).join('\n').trim():text};
  }
  function readSourceFields(notes){
    const input=document.getElementById('task-source-url');
    const values=fieldText(input.value).split('\n').map(x=>x.trim()).filter(Boolean);
    if(values.some(x=>!sourceHref(x))){
      modalFeedback('Enter one complete http or https link per line.',true);
      input.focus();
      return null;
    }
    const parts=splitNoteLinks(notes);
    return {notes:parts.notes,sourceUrl:[...new Set([...values,...parts.links])].join('\n')};
  }
  function sourceType(href){
    const {hostname:h,pathname:p,hash}=new URL(href);
    if(['mail.google.com','outlook.live.com','outlook.office.com','mail.yahoo.com','mail.icloud.com'].includes(h)||(/(^|\.)icloud\.com$/.test(h)&&/mail/i.test(p+hash)))return 'Email';
    if(/\.pdf$/i.test(p))return 'PDF';
    if(h==='docs.google.com')return ({document:'Doc',spreadsheets:'Sheet',presentation:'Slides',forms:'Form'})[p.split('/')[1]]||'Doc';
    if(h==='drive.google.com')return p.includes('/folders/')?'Folder':'File';
    if(h==='forms.gle')return 'Form';
    if(h==='calendar.google.com')return 'Calendar';
    return 'Web';
  }
  function sourceButton(links,index){
    const types=links.map(sourceType),type=types[index];
    const matches=types.filter(t=>t===type).length;
    return matches>1?type+' '+types.slice(0,index+1).filter(t=>t===type).length:type;
  }
  function suggestionsFor(title,links,status,notes,due){
    const options=[];
    const add=(...s)=>options.push(...s);
    const types=links.map(sourceType);
    if(/\b(reply|respond|email|follow up|follow-up|reach out|contact|send|text|thank|write back)\b/i.test(title)){
      const name=title.match(/^(?:reply to|respond to|follow up with|reach out to|email|contact|send|text|thank)\s+([A-Z][a-zÀ-ž'-]+)\b/i)?.[1];
      const greeting=name&&/^[A-Z]/.test(name)?'Hi '+name+', ':'';
      if(/\bthank\b/i.test(title))add('Start with “'+greeting+'thank you for…” and name one thing their help made possible.');
      if(/\b(reply|respond)\b/i.test(title)||types.includes('Email'))add('Pick the one question in the email that needs your answer. Draft that sentence first.');
      add('Try “'+greeting+'could you help me confirm…?” Finish with one specific question.',
        'Write the response you hope to get in one line. Turn it into a question the recipient can answer quickly.',
        'Start with the last point you agreed on. Add what has changed and the one decision you need now.');
    }
    if(/\b(meet|meeting|schedule|book|call|appointment|rsvp|arrange)\b/i.test(title))add(
      'Write the one question you want answered by the end of the conversation.',
      'Pick two times that leave enough room for travel or preparation. Offer the easier one first.',
      'Jot down what you already know and the one detail only the other person can confirm.');
    if(/\b(pay|payment|bill|invoice|reimburs\w*|receipt|expense\w*)\b/i.test(title))add(
      'Compare the amount and date on the latest statement with any pending or scheduled payment.',
      'Put the amount, payee and reference number together on one line so you can check them against the record.',
      'Look for the latest confirmation and check which period it covers.');
    if(/\b(draft|prepare|write|brief|post|memo|report|revise|presentation|outline|newsletter)\b/i.test(title))add(
      'Complete this sentence first. “The one thing I want the reader to remember is…”',
      'Write three rough lines. What changed? Why does it matter to this audience? What can they do next?',
      'Start with your strongest example and the source that supports it. Write the introduction last.');
    if(/\b(buy|order|choose|compare|decide|shop|find|research|select|review|check)\b/i.test(title))add(
      'Name the one requirement that would rule an option out. Check that first.',
      'Compare just two options on the factor that matters most. What information would change your pick?',
      'Write the question you need answered before you start looking. Stop at the first reliable answer and record its source.');
    if(types.includes('Sheet'))add('Filter the sheet to the relevant rows and check the most recent entry for a missing date or decision.');
    if(types.some(t=>['Doc','PDF','Slides'].includes(t)))add('Search the linked document for the key term in the task title. Pull out the one passage that affects your next move.');
    if(status)add('What is still unresolved after this update? “'+status.slice(0,110)+(status.length>110?'…':'')+'”');
    if(notes)add('Use your latest note as the starting point. “'+notes.slice(0,100)+(notes.length>100?'…':'')+'” Which part can you act on now?');
    if(due)add('Work back from '+due.slice(5).replace('-','/')+'. What needs someone else’s input? Ask for that first.');
    add('What would count as finished for “'+title+'”? Write the smallest result you would be happy with.',
      'Set a five-minute timer. Do the first part you can complete without waiting on anyone else.',
      'Finish the sentence “I could start this now if I had…” and get that one item.',
      'What could you leave out and still get the result you need? Start with what remains.');
    return options;
  }
  function generateSuggestion(){
    if(detailSaving||(addingTask&&pendingTask))return;
    const get=id=>document.getElementById(id);
    const title=get('task-modal-name').value.trim();
    if(!title){modalFeedback('Enter a task title first.',true);get('task-modal-name').focus();return;}
    const field=get('task-modal-prompt');
    const options=suggestionsFor(title,sourceList(get('task-source-url').value),get('latest-status').textContent||'',get('task-modal-notes').value.trim(),get('task-modal-due').value);
    const current=field.value.trim().replace(/ \(\d{2}\/\d{2}\/\d{2}\)$/,'');
    const next=options[(options.indexOf(current)+1)%options.length];
    const [y,m,d]=localDateStr().split('-');
    field.value=next+' ('+m+'/'+d+'/'+y.slice(-2)+')';
    field.style.height='auto';
    field.style.height=Math.min(170,field.scrollHeight+4)+'px';
    updateClearSuggestionButton();
    modalFeedback('Save task to keep this suggestion.');
  }
  function updateClearSuggestionButton(){
    const field=document.getElementById('task-modal-prompt');
    document.getElementById('clear-suggestion').disabled=
      detailSaving||Boolean(addingTask&&pendingTask)||!field.value;
  }
  function clearSuggestion(){
    const field=document.getElementById('task-modal-prompt');
    field.value='';
    field.style.height='';
    updateClearSuggestionButton();
    field.focus();
    modalFeedback(addingTask?'Suggestion cleared.':'Suggestion cleared. Save task to apply.');
  }
  function clearStatusUpdates(){
    clearStatusOnSave=true;
    renderStatus('');
    document.getElementById('task-details-save').focus({preventScroll:true});
    modalFeedback('Status updates cleared. Save task to apply.');
  }
  function linkLabel(href){
    const url=new URL(href);
    const host=url.hostname.replace(/^www\./,'');
    if(host==='mail.google.com')return 'Gmail conversation';
    if(host==='docs.google.com')return url.pathname.startsWith('/spreadsheets/')?'Google Sheet':'Google Doc';
    if(host==='drive.google.com')return url.pathname.includes('/folders/')?'Drive folder':'Drive file';
    return host;
  }
  function openSource(e){
    const anchor=e.target.closest('a[data-source]');
    if(!anchor)return;
    e.stopPropagation();
    if(e.ctrlKey||e.metaKey||e.shiftKey||e.altKey||!sourceHref(anchor.href))return;
    const win=window.open('about:blank','_blank','popup=yes,width=1100,height=820,resizable=yes,scrollbars=yes');
    if(win){
      win.opener=null;
      win.location.replace(anchor.href);
      e.preventDefault();
    }
  }
  function renderSources(){
    const list=document.getElementById('task-source-links');
    list.replaceChildren();
    const links=sourceList(document.getElementById('task-source-url').value);
    links.forEach((url,i)=>{
      const a=document.createElement('a');
      a.setAttribute('data-source','');
      a.href=url;a.target='_blank';a.rel='noopener noreferrer';
      a.title=url;a.textContent=(links.length>1?(i+1)+'. ':'')+linkLabel(url)+' ↗';
      list.append(a);
    });
  }
  function creationLabel(task){
    const raw=String(task.created||'').trim();
    const date=normalizeDue(raw.replace(/ \(estimated\)$/i,''));
    const author=/^(Grover|Suggested)(?:\s|$)/i.test(task.createdBy||'')?'Grover ':'';
    if(!date)return author+'Date unknown';
    const [y,m,d]=date.split('-');
    return author+m+'/'+d+'/'+y+(/estimated/i.test(raw)?' (estimated)':'');
  }
  function renderStatus(value){
    const section=document.getElementById('task-status'),body=document.getElementById('status-history');
    body.replaceChildren();
    section.hidden=!value.trim();
    const entries=noteHistory(value);
    document.getElementById('latest-status').textContent=entries[0]?.text||'';
    const more=document.getElementById('earlier-status');
    more.open=false;
    more.hidden=entries.length<2;
    for(const entry of entries.slice(1)){
      const p=document.createElement('p');p.textContent=entry.text;body.append(p);
    }
  }
  function refreshTaskModal(task){
    const completeButton=document.getElementById('task-complete');
    completeButton.hidden=addingTask||!task.id;
    completeButton.textContent=completed(task)?'Reopen':'Completed';
    document.getElementById('task-delete').hidden=addingTask||!task.id;
    document.getElementById('task-accept').hidden=addingTask||!isSuggested(task);
    document.getElementById('task-modal-title').textContent=task.task;
    document.getElementById('task-modal-meta').textContent=[addingTask?'':creationLabel(task),isSuggested(task)?'Suggested':'',task.recurrence?'↻ '+describe(task.recurrence):''].filter(Boolean).join(' · ');
    document.getElementById('task-modal-name').value=task.task;
    document.getElementById('task-modal-priority').value=priorityValue(task);
    document.getElementById('task-modal-due').value=normalizeDue(task.due);
    document.getElementById('task-modal-prompt').style.height='';
    document.getElementById('task-modal-prompt').value=task.note||'';
    updateClearSuggestionButton();
    clearStatusOnSave=false;
    renderStatus(task.statusUpdates||'');
    document.getElementById('task-source-url').value=task.sourceUrl||'';
    document.getElementById('source-editor').open=addingTask;
    renderSources();
    categoryOptions(task);fillRepeat(task);setTags(task);
    const notes=document.getElementById('task-modal-notes');
    const history=document.getElementById('notes-history');
    history.replaceChildren();
    history.hidden=true;
    document.getElementById('new-note-update').hidden=true;
    noteFields=addingTask?[]:noteHistory(task.notes);
    notes.value=noteFields[0]?.text??task.notes??'';
    noteFields.forEach((entry,i)=>{
      entry.input=i?historyInput(entry.text,'Earlier note '+i):notes;
      if(i)history.append(entry.input);
    });
    const showNotesReader=!addingTask&&Boolean(notes.value.trim());
    document.getElementById('notes-summary').textContent=noteFields.length>1?'Latest of '+noteFields.length+' · Click to edit history':'';
    notes.hidden=showNotesReader;
    document.getElementById('task-notes-reader').hidden=!showNotesReader;
    if(showNotesReader)renderNotesReader(notes.value);
  }
  function openTaskModal(task,focusField='task-modal-close'){
    document.getElementById("latest-note-tip").hidden=true;
    if(detailSaving||priorityWrites.has(task.id)||dateWrites.has(task.id))return;
    if(priorityDrafts.has(task.id)){
      savePriorityDraft(task).then(()=>openTaskModal(task,focusField));
      return;
    }
    document.getElementById('new-task-pin').hidden=true;
    document.getElementById('task-details-save').textContent='Save';
    detailTask=task;
    refreshTaskModal(task);
    modalFeedback('');
    document.getElementById('task-modal').style.display='flex';
    document.getElementById(focusField).focus();
  }
  function openAddTask(){
    if(detailSaving)return;
    addingTask=true;
    detailTask=null;
    const [,task='',tag='',due='',priority='Medium',notes='',,today=false,note='',,,statusUpdates='',sourceUrl='']=pendingTask?.values||[];
    const draft=pendingTask?.values||[];
    const context=activeTab==='tasks'?ui('task-domain').value:'';
    const suggested=focusedCategory||TASK_SECTIONS.find(r=>r[0]===context)?.[2]||'';
    refreshTaskModal({task,tag:pendingTask?tag:suggested,due,priority,note,notes,statusUpdates,sourceUrl,recurrence:draft[9]||'',streams:draft[14],partners:draft[15],mainStream:draft[16]});
    document.getElementById('task-modal-title').textContent='Add task';
    document.getElementById('task-modal-meta').textContent='';
    document.getElementById('new-task-pin').hidden=false;
    document.getElementById('new-task-today').checked=today;
    document.getElementById('task-modal').style.display='flex';
    modalFeedback('');
    setDetailSaving(false);
    document.getElementById(pendingTask?'task-details-save':'task-modal-name').focus();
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

  // appendCells uses the tab ID and starts each row in A. Range append may
  // instead discover a table in another column after a gap in the data.
  function appendFromA(id,sheetId,fields){
    const values=fields.map(value=>({userEnteredValue:typeof value==='boolean'?{boolValue:value}:{stringValue:String(value??'')}}));
    return categoryStructure(id,[{appendCells:{sheetId,rows:[{values}],fields:'userEnteredValue'}}]);
  }
  function matchesAddedRow(entry,values){
    return values.every((value,i)=>{
      const cell=String(entry[i]??'');
      if((i===3||i===13)&&value&&normalizeDue(cell)===value)return true;
      return typeof value==='boolean'?cell.toUpperCase()===String(value).toUpperCase():cell===String(value??'');
    });
  }
  async function appendAndVerifyTask(fields){
    let rows=await readTaskRows();
    const header=rows[0]||[];
    if(header[0]!=='Task ID'||header[1]!=='Task'||header[9]!=='Recurrence'||header[13]!=='Date created'||!hasSourceColumns(header.slice(10,13)))throw Error('The Tasks headers changed. No new task was written.');
    if(!pendingTask){
      const values=[nextTaskId(rows),...fields];
      if(!tagsReady(header)){
        if(values.slice(14).some(Boolean))throw Error('The SSFB tag columns are unavailable.');
        values.length=14;
      }
      values[13]=todayStr();
      pendingTask={values};
    }
    const values=pendingTask.values;
    function check(){
      const matching=rows.filter(entry=>entry[0]===values[0]);
      if(!matching.length)return false;
      if(matching.length!==1||!matchesAddedRow(matching[0],values)){
        loadTaskRows(rows);
        pendingTask=null;
        throw Error('Another save used this task ID. Check the list before retrying.');
      }
      pendingTask=null;
      loadTaskRows(rows);
      return true;
    }
    if(check())return values[0];
    let failure;
    try{await appendFromA(SPREADSHEET_ID,CFG.tasksTab,values);}
    catch(e){failure=e;}
    rows=await readTaskRows();
    if(check())return values[0];
    if(failure)throw Error(failure.message+' Press Save to retry.');
    throw Error('Task not yet visible. Press Save to verify and retry.');
  }

  async function submitNewTask(){
    if(detailSaving)return;
    const form=document.getElementById('task-modal-edit');
    const title=ui('task-modal-name').value.trim();
    if(!title){
      modalFeedback('Enter a task title.',true);
      form.querySelector('#task-modal-name').focus();
      return;
    }
    const source=readSourceFields(form.querySelector('#task-modal-notes').value);
    if(!source)return;
    if(!navigator.onLine){
      modalFeedback('Reconnect to the internet to add this task.',true);
      return;
    }
    if(!loadValidToken()){
      resumeAdd=true;
      modalFeedback(tokenClient?'Reconnect to Google to finish saving.':'Google sign-in is unavailable. Refresh the app when online.',true);
      connect();
      return;
    }
    let rule,tags;
    try{rule=ruleValue();tags=metadata();}catch(e){modalFeedback(e.message,true);return;}
    const fields=[
      title,readTaskCategory(),rule?'':form.querySelector('#task-modal-due').value,
      form.querySelector('#task-modal-priority').value,source.notes,
      false,form.querySelector('#new-task-today').checked,form.querySelector('#task-modal-prompt').value,
      rule,'','',source.sourceUrl,'',tags.streams,tags.partners,tags.mainStream
    ];
    if(needsPromotion({due:fields[2],priority:fields[3]}))fields[3]='Medium';
    setDetailSaving(true);
    modalFeedback(pendingTask?'Checking save…':'Adding task…');
    try{
      const save=()=>appendAndVerifyTask(fields);
      let entered=false,id;
      try{
        if(navigator.locks?.request)id=await navigator.locks.request(PREFIX+'_add_task',()=>{entered=true;return save();});
        else{entered=true;id=await save();}
      }catch(error){if(entered)throw error;id=await save();}
      const added={...currentTask(id)};
      recordAction(++actionNumber,added,'Task added',()=>removeTask(added));
    }catch(error){
      const button='Save';
      const message=!accessToken?'Google sign-in expired. Press '+button+' to reconnect.':
        pendingTask&&/^HTTP /.test(error.message)?'The save is unconfirmed. Press Save to verify and retry.':error.message;
      modalFeedback(message,true);
      return;
    }finally{
      setDetailSaving(false);
    }
    closeTaskModal();
    ui('stream-filter').value=ui('partner-filter').value='';
    setTab(fields[6]?'today':'tasks');
    const domain=document.getElementById('task-domain');
    if(!matchesTaskSection({tag:fields[1]},domain.value)){
      domain.value='all';
      render();
    }
    setStatus('Task added · '+title);
    if(lastAction?.label.startsWith('Task added'))showLastTask().catch(()=>{});
  }

  async function deleteTask(){
    const task=detailTask;
    if(!task||addingTask||detailSaving)return;
    document.getElementById('delete-check').close();
    setDetailSaving(true);
    modalFeedback('Deleting task…');
    try{
      const restore=await removeTask({...task});
      recordAction(++actionNumber,task,'Deleted',restore);
      setDetailSaving(false);
      closeTaskModal();
      render();
      setStatus('Task deleted.');
    }catch(error){setDetailSaving(false);modalFeedback('Could not delete task. '+error.message,true);}
  }
  async function saveTaskDetails(accept=false,changeCompletion=false){
    const task=detailTask;
    if(!task||detailSaving)return;
    const nameInput=document.getElementById('task-modal-name');
    const title=nameInput.value.trim(),priority=document.getElementById('task-modal-priority').value;
    let rule,tags;
    try{rule=ruleValue();tags=metadata();}catch(e){modalFeedback(e.message,true);return;}
    if(changeCompletion&&rule!==task.recurrence){modalFeedback('Save the new repeat schedule before completing an occurrence.',true);return;}
    const tag=readTaskCategory(),due=rule?(rule===task.recurrence?normalizeDue(task.due):''):ui('task-modal-due').value;
    const note=document.getElementById('task-modal-prompt').value;
    const notes=readNoteHistory();
    if(!title){modalFeedback('Task title cannot be empty.',true);nameInput.focus();return;}
    const source=readSourceFields(notes);
    if(!source)return;
    const changes=[];
    if(rule!==task.recurrence){
      changes.push(['J','recurrence',rule]);
      if(rule&&task.done)changes.push(['G','done',false]);
    }
    for(const [col,key] of tagFields)if(tags[key]!==String(task[key]||''))changes.push([col,key,tags[key]]);
    if(title!==String(task.task||'').trim())changes.push(['B','task',title]);
    if(tag!==String(task.tag||''))changes.push(['C','tag',tag]);
    if(due!==normalizeDue(task.due))changes.push(['D','due',due]);
    const dueChanged=due!==normalizeDue(task.due);
    const promote=dueChanged&&needsPromotion({...task,due,priority});
    const chosen=promote?'Medium':priority;
    if(chosen!==priorityValue(task))changes.push(['E','priority',chosen]);
    if(source.notes!==fieldText(task.notes))changes.push(['F','notes',source.notes]);
    if(note!==fieldText(task.note))changes.push(['I','note',note]);
    if(clearStatusOnSave&&task.statusUpdates)changes.push(['L','statusUpdates','']);
    if(source.sourceUrl!==String(task.sourceUrl||''))changes.push(['M','sourceUrl',source.sourceUrl]);
    const markDone=changeCompletion&&!completed(task);
    const recurringChange=changeCompletion&&!!task.recurrence;
    if(changeCompletion&&!task.recurrence)changes.push(['G','done',markDone]);
    if(changes.length||accept)acceptSuggestion(task,changes);
    if(!changes.length&&!recurringChange){modalFeedback('No changes to save.');return;}
    setDetailSaving(true);modalFeedback('Saving task…');
    const action=changeCompletion&&!recurringChange?(markDone?'Completed':'Reopened'):accept?'Accepted':'Task edited';
    const commit=rememberFields(task,changes,action);
    try{
      if(changes.length){
        await saveDetailFields(task,changes);
        commit();
      }
      if(recurringChange){
        await toggleDone(task,markDone);
        if(completed(task)!==markDone){
          modalFeedback((changes.length?'Edits saved. ':'')+'Could not update today’s completion. Check your connection and retry.',true);
          return;
        }
      }
      if(dueChanged){setUnpinned(task,false);render();}
      if(changes.some(([col])=>col==='E'))rememberPriorityChoice(task);
    }catch(e){
      modalFeedback('Task save failed: '+e.message,true);
      return;
    }finally{
      setDetailSaving(false);
    }
    if(detailTask!==task)return;
    if(accept){
      refreshTaskModal(task);
      modalFeedback('Task accepted.');
    }else{
      closeTaskModal();
    }
  }
  function closeTaskModal(){
    if(detailSaving)return;
    document.getElementById('task-modal').style.display='none';detailTask=null;
    if(addingTask){
      resumeAdd=false;addingTask=false;
      document.getElementById('add-task').focus();
    }
    if(pendingTask)setStatus('Task save is unconfirmed. Open Add task and press Save.');
  }

  function visibleTask(task) {
    if(fixed(task))return !task.done;
    if (task.recurrence) {
      // Keep the existing recurrence and weekly-quota rules, but hide today's completion.
      if (task.done) return false; // Retired recurring definitions remain suppressed.
      return recurringVisible(task) && (showCompleted || !recurringCompletedToday(task));
    }
    return showCompleted || !task.done;
  }

  const PRIORITY_GROUPS = [
    ['High','High Priority'],['Medium','Medium Priority'],
    ['Low','Low Priority'],['','Select Priority'],
  ];
  const NEXT_PRIORITY = {Low:'Medium',Medium:'High',High:'','':'Low'};
  function priorityValue(task){
    const priority=String(task.priority||'').trim().toLowerCase();
    return PRIORITY_GROUPS.find(([value])=>value.toLowerCase()===priority)?.[0]||'';
  }
  function rankPriority(task){
    const priority=priorityValue(task);
    return PRIORITY_GROUPS.findIndex(([value])=>value===priority);
  }
  function updatePriorityButton(button,task){
    const priority=priorityDrafts.get(task.id)?.priority??priorityValue(task);
    const next=NEXT_PRIORITY[priority];
    const currentLabel=priority?priority+' Priority':'Select Priority';
    const nextLabel=next?next+' Priority':'Select Priority';
    const label=currentLabel+'. Change to '+nextLabel+'.';
    button.title=label;
    button.setAttribute('aria-label',task.task+'. '+label);
    button.replaceChildren();
    if(priority){
      const flag=document.createElement('span');
      flag.className='priority-flag priority-'+priority.toLowerCase();
      flag.setAttribute('aria-hidden','true');
      button.append(flag);
    }
  }
  const completed = t => t.recurrence ? recurringCompletedToday(t) : t.done;
  const dateKey = t => {
    const d=fixed(t)?nextEvent(t)?.date:normalizeDue(t.due);
    return /^\d{4}-\d{2}-\d{2}$/.test(d) ? d : '9999-99-99';
  };
  const TASK_SECTIONS=[
    ['ssfb','SSFB','W-SSFB'],['gbd','GBD','W-GBD'],['dna','DNA','W-DNA'],
    ['carolina','Carolina St.','W-CaSt'],['personal','Personal','P']
  ];
  const byRoot=new Map(TASK_SECTIONS.map(row=>[row[2],row]));
  const byLabel=new Map(TASK_SECTIONS.map(row=>[row[1],row[2]]));
  const taskSection=p=>p.section;
  const projectKey=p=>p.code||p.label;
  const modeKey=PREFIX+'_category_order';
  let personalMode=localStorage.getItem(modeKey)==='personal';
  function orderedSections(){
    return personalMode?[4,2,1,3,0].map(i=>TASK_SECTIONS[i]):TASK_SECTIONS;
  }
  function setOrderMode(personal){
    personalMode=personal;
    localStorage.setItem(modeKey,personal?'personal':'work');
    render();
  }
  function rootFor(code){
    if(!code)return '';
    const root=categoryRoot(code,taxonomyParent);
    return byRoot.has(root)?root:byLabel.get(code)|| (root==='W'?'W-SSFB':'');
  }
  function categoryPath(code){
    const path=[],visited=new Set();
    while(code&&taxonomy[code]&&!visited.has(code)){
      path.unshift(code);
      visited.add(code);
      code=taxonomyParent[code];
    }
    return path;
  }
  function assignedCodes(task){
    const tags=taskTags(task.tag);
    const known=tags.filter(t=>Object.hasOwn(taxonomy,t));
    if(known.length)return known;
    if(tags.some(code=>/^W(?:\.|$)/.test(code)))return ['W-SSFB'];
    const root=byLabel.get(tags[0])||tags.find(t=>byRoot.has(t));
    return root?[root]:[];
  }
  function projectFor(task){
    const codes=assignedCodes(task);
    const tag=codes.find(t=>taxonomyParent[t])||codes[0];
    const root=rootFor(tag);
    const [section,label]=byRoot.get(root)||['other','Uncategorized'];
    const code=topLevelCategory(tag)||root;
    const domain=root==='P'?'personal':'work';
    const order=Object.keys(taxonomy).indexOf(code);
    return {section,domain,code,root,label:code===root?label:taxonomy[code]||label,order:code===root?-1:order};
  }
  const matchesTaskSection=(task,section)=>section==='all'||taskSection(projectFor(task))===section;
  const WORK_PROJECT_HUES = new Map([
    ['SSFB',193],
    ['Carolina St.',34],
    ['Volunteering',138],
    [CRM_PROJECT,270],
    ['Partners Engagement',329],
  ]);
  const PERSONAL_PROJECT_HUES = [215,156,5,310,100,48,22,284,185,245];
  function projectHue(project){
    const key=projectKey(project);
    let hash=0;
    for(const char of key) hash=(Math.imul(hash,31)+char.charCodeAt(0))>>>0;
    const assigned=project.domain==='work'?WORK_PROJECT_HUES.get(project.label):PERSONAL_PROJECT_HUES[project.order-10];
    return assigned??hash%360;
  }
  function setProjectColor(element,project){
    const siblings=Object.keys(taxonomy).filter(c=>taxonomyParent[c]===project.root);
    element.style.setProperty('--project-hue',secondaryCategoryHues(siblings)[siblings.indexOf(project.code)]??projectHue(project));
  }
  function projectCategory(task,project){
    const codes=assignedCodes(task);
    return codes.filter(c=>c!==project.code&&taxonomyParent[c]&&!codes.some(d=>d!==c&&categoryPath(d).includes(c)))
      .map(c=>categoryPath(c).slice(2).map(taxonomyLabel).join(' › ')).filter(Boolean).join(' · ');
  }
  const compareProjects=(a,b)=>a.order-b.order||a.label.localeCompare(b.label,undefined,{numeric:true,sensitivity:'base'});
  function compareTasks(a,b,mode=sortMode){
    const doneOrder=Number(completed(a))-Number(completed(b));
    if(doneOrder) return doneOrder;
    const priority=rankPriority(a)-rankPriority(b), due=dateKey(a).localeCompare(dateKey(b));
    const title=a.task.localeCompare(b.task,undefined,{numeric:true,sensitivity:'base'});
    if(mode==='date') return due||priority||title;
    if(mode==='project') return compareProjects(projectFor(a),projectFor(b))||priority||due||title;
    if(mode==='workflow') return priority||due||compareProjects(projectFor(a),projectFor(b))||title;
    return priority||due||title;
  }

  function dueLabel(task,now=new Date()){
    const date=normalizeDue(task.due);
    if(fixed(task))return readable(nextEvent(task)?.date);
    if(task.recurrence||!date)return '';
    const due=new Date(date+'T12:00:00');
    const days=(Date.UTC(due.getFullYear(),due.getMonth(),due.getDate())-Date.UTC(now.getFullYear(),now.getMonth(),now.getDate()))/86400000;
    const weekday=due.toLocaleDateString('en-US',{weekday:'long'});
    const sunday=(7-now.getDay())%7;
    const label=days<0?(task.done?'':'Overdue'):days===0?'Today':days===1?'Tomorrow':
      days<=sunday?weekday:days<=sunday+7?'Next '+weekday.slice(0,3)+'.':'';
    return (label?label+' ':'')+shortDate(date);
  }
  function shortDate(date){
    const [,month,day]=date.split('-');
    return Number(month)+'/'+Number(day);
  }

  function datePeriods(now=new Date()){
    const y=now.getFullYear(),m=now.getMonth(),d=now.getDate();
    const day=n=>new Date(y,m,d+n,12);
    const periods=[];
    let cursor=day(0);
    function add(label,last,quarter=false){
      const start=cursor<=last?localDateStr(cursor):null;
      if(!start&&quarter)return;
      periods.push({label,start,end:localDateStr(last),rows:[]});
      if(start){
        cursor=new Date(last);
        cursor.setDate(cursor.getDate()+1);
      }
    }
    add('Today',day(0));
    add('Tomorrow',day(1));
    const sunday=(7-now.getDay())%7;
    for(let i=2;i<=sunday;i++)add(day(i).toLocaleDateString('en-US',{weekday:'long'}),day(i));
    add('Next Week',day(sunday+7));
    for(let i=0;i<2;i++){
      const end=new Date(y,m+i+1,0,12);
      add(end.toLocaleDateString('en-US',{month:'long'}),end);
    }
    for(let i=0;i<=4;i++){
      const end=new Date(y,3*(Math.floor(m/3)+1+i),0,12);
      add('Q'+(1+Math.floor(end.getMonth()/3))+' '+end.getFullYear(),end,true);
    }
    periods.push({label:'Later',start:localDateStr(cursor),end:'9999-12-31',rows:[]},
      {label:'No Due Date',start:'',end:null,rows:[]});
    return periods;
  }

  const dateWrites=new Set();
  let draggedTask=null;
  async function moveDate(task,period){
    if(task.recurrence||task.done||detailSaving||dateWrites.has(task.id)||period.start===null)return;
    const target=datePeriods().find(p=>p.label===period.label);
    if(!target||target.start!==period.start){refreshDay();setStatus('Dates changed. Choose a group again.');return;}
    const due=target.start;
    if(!due&&!normalizeDue(task.due)&&!isToday(task))return;
    if(priorityDrafts.has(task.id)&&!priorityWrites.has(task.id))await savePriorityDraft(task);
    if(priorityWrites.has(task.id)||dateWrites.has(task.id)){setStatus('Wait for the priority to save and try again.');return;}
    const changes=[];
    if(due!==normalizeDue(task.due))changes.push(['D','due',due]);
    if(task.todayFlag==='TRUE'&&due!==todayStr())changes.push(['H','todayFlag','FALSE']);
    if(needsPromotion({...task,due})&&due!==normalizeDue(task.due))changes.push(['E','priority','Medium']);
    if(!changes.length&&!unpinnedToday().has(task.id))return;
    acceptSuggestion(task,changes);
    const commit=rememberFields(task,changes,'Rescheduled');
    dateWrites.add(task.id);
    try{
      if(changes.length)await saveDetailFields(task,changes);
      setUnpinned(task,false);
      commit();
      render();
      setStatus(due?'Rescheduled for '+shortDate(due)+'.':'Due date cleared.');
    }catch(error){setStatus('Reschedule failed: '+error.message);}
    finally{dateWrites.delete(task.id);}
  }
  function chooseDate(task){
    const dialog=document.createElement('dialog');
    dialog.className='date-choices';
    const heading=document.createElement('h3');
    heading.textContent='Set date for “'+task.task+'”';
    dialog.append(heading);
    for(const period of datePeriods()){
      if(period.start===null||period.label==='Later')continue;
      const button=document.createElement('button');
      button.textContent=period.start?period.label+' · '+shortDate(period.start):'Clear due date';
      button.addEventListener('click',()=>{dialog.close();moveDate(task,period);});
      dialog.append(button);
    }
    const cancel=document.createElement('button');
    cancel.textContent='Cancel';
    cancel.addEventListener('click',()=>dialog.close());
    dialog.append(cancel);
    dialog.addEventListener('close',()=>dialog.remove());
    document.body.append(dialog);
    dialog.showModal();
  }
  function dropPriority(task,priority){
    if(detailSaving||undoing||priorityWrites.has(task.id)||dateWrites.has(task.id))return;
    const draft=priorityDrafts.get(task.id);
    clearTimeout(draft?.timer);
    if(priority===priorityValue(task)){
      if(draft){
        priorityDrafts.delete(task.id);
        if(lastAction?.number===draft.number){lastAction=null;updateUndo();}
        render();
      }
      return;
    }
    priorityDrafts.set(task.id,{number:++actionNumber,priority});
    return savePriorityDraft(task);
  }
  const projectMode=()=>activeTab==='tasks'&&sortMode==='project'&&!focusedCategory;
  const destinationCode=task=>{
    const codes=assignedCodes(task);
    const leaves=codes.filter(c=>!codes.some(d=>d!==c&&categoryPath(d).includes(c)));
    return leaves.length===1?leaves[0]:'';
  };
  let assignmentTask=null;
  const assignment=id=>document.getElementById('assignment'+(id?'-'+id:''));
  function openAssignment(task=null){
    if(assignment().open)return;
    assignmentTask=task;
    assignment('title').textContent=task?'Move “'+task.task+'”':'Add category';
    assignment('label').textContent=task?'Destination':'Parent category';
    assignment('save').textContent=task?'Move task':'Add category';
    assignment('name-label').hidden=!!task;
    assignment('name-label').style.display=task?'none':'block';
    assignment('name').disabled=!!task;
    assignment('name').value='';
    assignment('error').textContent='';
    const select=assignment('parent');
    select.replaceChildren(new Option('Choose a category',''));
    const order=taxonomyOrder();
    for(const [,label,root] of orderedSections()){
      if(!taxonomy[root])continue;
      select.add(new Option(label,root));
      for(const code of order){
        if(rootFor(code)!==root||!taxonomyParent[code]||(!task&&taxonomyParent[code]!==root))continue;
        select.add(new Option(categoryPath(code).map(taxonomyLabel).join(' › '),code));
      }
    }
    const filter=document.getElementById('task-domain').value;
    select.value=task?destinationCode(task):focusedCategory?topLevelCategory(focusedCategory):
      activeTab==='tasks'?TASK_SECTIONS.find(r=>r[0]===filter)?.[2]||'':'';
    assignment().showModal();
    (select.value&&!task?assignment('name'):select).focus();
  }
  async function addCategory(parent,name){
    if(!categoryOnline()||categoryMoves.length||categorySaving)throw new Error('Wait for category changes to finish and check your connection.');
    name=name.trim();
    if(!name)throw new Error('Enter a name.');
    categorySaving=true;
    categoryRefreshId++;
    try{
      const rows=await readCategories();
      const target=rows.find(r=>r.code===parent);
      if(!target||rows.find(r=>r.code===target.parent)?.parent)throw new Error('Choose a primary or secondary category.');
      if(rows.some(r=>r.parent===parent&&r.label.trim().localeCompare(name,undefined,{sensitivity:'base'})===0))
        throw new Error('This parent already has a category with that name.');
      const prefix=parent+'.';
      const suffixes=rows.filter(r=>r.code.startsWith(prefix)).map(r=>Number(r.code.slice(prefix.length).split('.')[0])).filter(Number.isSafeInteger);
      const code=prefix+(Math.max(0,...suffixes)+1);
      await confirmCategoryStructure(rows);
      await appendFromA(TAXONOMY_SHEET_ID,await taxonomySheetId(),[code,name,parent,target.domain,'']);
      const saved=await readCategories();
      cacheCategories(saved);
      if(!saved.some(r=>r.code===code&&r.label===name&&r.parent===parent))throw new Error('Refresh Categories to check whether the addition saved.');
      return code;
    }finally{categorySaving=false;}
  }
  async function saveAssignment(event){
    event.preventDefault();
    const button=assignment('save');
    if(button.disabled)return;
    const parent=assignment('parent').value,task=assignmentTask;
    button.disabled=true;
    assignment('cancel').disabled=true;
    assignment().oncancel=e=>e.preventDefault();
    try{
      if(task)await moveProjectTask(task,parent);
      else{
        const code=await addCategory(parent,assignment('name').value);
        render();
        const message='Added '+taxonomy[code]+' under '+taxonomy[parent]+'.';
        if(activeTab==='categories')categoryPageStatus(message);else setStatus(message);
      }
      assignment().close();
    }catch(e){assignment('error').textContent=e.message;}
    finally{button.disabled=false;assignment('cancel').disabled=false;assignment().oncancel=null;}
  }
  const taskMoves=new Set();
  async function moveProjectTask(task,code){

    if(!taxonomy[code]||categorySaving||categoryMoves.length||taskMoves.has(task.id)||undoing)throw new Error('Choose an available category after saving finishes.');
    if(task.tag===code)return;
    const changes=[['C','tag',code]];
    const commit=rememberFields(task,changes,'Moved to '+taxonomyLabel(code));
    taskMoves.add(task.id);
    try{await saveDetailFields(task,changes);commit();}
    finally{taskMoves.delete(task.id);}
  }
  function showMoveTarget(){document.getElementById('move-anywhere').hidden=false;}
  function hideMoveTarget(){document.getElementById('move-anywhere').hidden=true;}
  function dropProject(task,code){
    hideMoveTarget();
    if(code==='choose')return openAssignment(task);
    moveProjectTask(task,code).catch(e=>setStatus(e.message));
  }
  function markDestination(el,code){
    if(!code)return;
    el.dataset.destination=code;
    enableDrop(el,task=>dropProject(task,code));
    el.classList.remove("drop-target");
  }
  function startTaskPointer(event,grip,task){
    if(event.button!==0||!event.isPrimary||undoing)return;
    event.stopPropagation();
    grip.suppressClick=false;
    const controller=new AbortController(),opts={signal:controller.signal,capture:true};
    const pointer=event.pointerId;
    let x=event.clientX,y=event.clientY,active=false,hover=null,frame;
    const source=grip.closest('.item');
    try{grip.setPointerCapture(pointer);}catch{}
    function highlight(){
      const next=document.elementFromPoint(x,y)?.closest('[data-destination]');
      if(next===hover)return;
      hover?.classList.remove('drop-active');
      hover=next===source?null:next;
      hover?.classList.add('drop-active');
    }
    function scroll(){
      const delta=y<42?-9:y>window.innerHeight-42?9:0;
      if(delta&&hover?.dataset.destination!=='choose'){window.scrollBy(0,delta);highlight();}
      frame=requestAnimationFrame(scroll);
    }
    function finish(e,save){
      if(e.pointerId!==pointer)return;
      controller.abort();cancelAnimationFrame(frame);
      if(!active)return;
      if(save){x=e.clientX;y=e.clientY;highlight();}
      hover?.classList.remove('drop-active');
      source.classList.remove('dragging');
      hideMoveTarget();
      if(save&&hover)dropProject(task,hover.dataset.destination);
    }
    window.addEventListener('dragstart',e=>e.preventDefault(),opts);
    window.addEventListener('pointermove',e=>{
      if(e.pointerId!==pointer)return;
      x=e.clientX;y=e.clientY;
      if(!active){
        if(Math.hypot(x-event.clientX,y-event.clientY)<5)return;
        grip.suppressClick=active=true;
        source.classList.add('dragging');showMoveTarget();scroll();
      }
      highlight();
    },opts);
    window.addEventListener('pointerup',e=>finish(e,true),opts);
    window.addEventListener('pointercancel',e=>finish(e,false),opts);
    window.addEventListener('blur',()=>finish(event,false),opts);
  }

  function enableDateMove(row,task){
    row.querySelector('.move-date').addEventListener('click',e=>{e.stopPropagation();chooseDate(task);});
    if(activeTab==='tasks')enableTaskDrag(row,task);
  }
  function enableTaskDrag(row,task){
    row.draggable=true;
    row.addEventListener('dragstart',e=>{
      if(e.target!==row||dateWrites.has(task.id)||priorityWrites.has(task.id)||undoing){e.preventDefault();return;}
      draggedTask=task;
      if(projectMode())showMoveTarget();
      e.dataTransfer.effectAllowed='move';
      e.dataTransfer.setData('text/plain',task.id);
      row.classList.add('dragging');
    });
    row.addEventListener('dragend',()=>{
      draggedTask=null;
      hideMoveTarget();
      row.classList.remove('dragging');
      document.querySelectorAll('.drop-active').forEach(el=>el.classList.remove('drop-active'));
    });
  }
  function enableDrop(section,onDrop){
    section.classList.add('drop-target');
    section.addEventListener('dragover',e=>{
      if(!draggedTask)return;
      e.preventDefault();
      e.dataTransfer.dropEffect='move';
      section.classList.add('drop-active');
    });
    section.addEventListener('dragleave',e=>{
      if(!section.contains(e.relatedTarget))section.classList.remove('drop-active');
    });
    section.addEventListener('drop',e=>{
      if(!draggedTask)return;
      e.preventDefault();
      section.classList.remove('drop-active');
      const task=draggedTask;
      draggedTask=null;
      return onDrop(task);
    });
  }

  function taskRow(t){
    const checked=completed(t), pinned=isToday(t), progress=t.recurrence?recurringProgress(t):'';
    const row=document.createElement('div');
    row.className='item'+(checked&&!fixed(t)?' done':'');
    const due=dueLabel(t);
    const movable=sortMode==='date'&&!t.recurrence&&!checked;
    const meta=progress?[progress+' this week']:fixed(t)&&checked?['Recorded today · Next occurrence shown']:[];
    const prompt=String(t.note||'').trim();
    const links=sourceList(t.sourceUrl);
    const hasStatus=Boolean(t.statusUpdates?.trim());
    const hasSourceActions=hasStatus||links.length;
    const latestNote=noteHistory(t.notes)[0]?.text||'';
    row.innerHTML=`
      <label class="check-hit"><input type="checkbox" aria-label="Complete: ${escapeHtml(t.task)}" ${checked?'checked':''}/></label>
      <div class="task-body">
        <div class="content${hasSourceActions?' has-source-actions':''}">
          <div class="label">${escapeHtml(t.task)}${isSuggested(t)?' <span class="suggested-badge">Suggested</span>':''}${latestNote?' <span class="note-flag" tabindex="0" aria-label="Latest note" aria-describedby="latest-note-tip">📝</span>':''}</div>
          ${chips(t)}
          ${prompt?`<div class="task-prompt">${escapeHtml(prompt)}</div>`:''}
          ${meta.length?`<div class="proj">${escapeHtml(meta.join(' · '))}</div>`:''}
        </div>
        ${hasSourceActions?`<div class="task-source-actions">
          ${hasStatus?'<button type="button" class="source-action status-action">Status</button>':''}
          ${links.map((url,i)=>`<a class="source-action" data-source href="${escapeHtml(url)}" title="${escapeHtml(linkLabel(url))}" target="_blank" rel="noopener noreferrer">${sourceButton(links,i)}</a>`).join('')}
        </div>`:''}
      </div>
      <div class="task-controls">
      <button type="button" class="priority-btn" data-task-id="${escapeHtml(t.id)}"></button>
      <button type="button" class="today-btn ${pinned?'active':''}" aria-pressed="${pinned}" aria-label="${pinned?'Unpin from Today':'Pin to Today'}" title="${pinned?'Unpin from Today':'Pin to Today'}"></button>
      ${movable?`<button type="button" class="move-date due-col${isOverdue(t)?' overdue':''}" title="Move to a date group" aria-label="Reschedule ${escapeHtml(t.task)}, ${escapeHtml(due||'no due date')}">${escapeHtml(due||'Set date')}</button>`:
        due?`<div class="due-col${isOverdue(t)?' overdue':''}">${escapeHtml(due)}</div>`:''}
      </div>`;
    if(fixed(t)&&checked){
      row.querySelector('input').checked=false;
      row.querySelector('input').disabled=true;
      row.querySelector('.check-hit').title='Recorded today. Use Edit to reopen.';
    }
    if(projectMode()){
      const code=destinationCode(t);
      if(code)markDestination(row,code);
      enableTaskDrag(row,t);
      const grip=document.createElement('button');
      grip.className='category-handle task-grip';
      grip.type='button';
      grip.title='Drag to move or tap to choose a category';
      grip.setAttribute('aria-label','Move '+t.task+' to another category');
      row.prepend(grip);
      grip.addEventListener('pointerdown',e=>startTaskPointer(e,grip,t));
      grip.onclick=e=>{e.stopPropagation();if(!grip.suppressClick||!e.detail)openAssignment(t);};
      grip.oncontextmenu=e=>e.preventDefault();
    }
    if(movable)enableDateMove(row,t);
    if(sortMode==='priority'&&!checked)enableTaskDrag(row,t);
    row.querySelector('.check-hit').addEventListener('click',e=>e.stopPropagation());
    row.querySelector('input').addEventListener('change',e=>toggleDone(t,e.target.checked));
    const priorityButton=row.querySelector('.priority-btn');
    updatePriorityButton(priorityButton,t);
    priorityButton.addEventListener('click',e=>{e.stopPropagation();cycleTaskPriority(t,e.currentTarget);});
    row.querySelector('.today-btn').addEventListener('click',e=>{e.stopPropagation();toggleTodayShared(t,!pinned);});
    row.querySelector('.status-action')?.addEventListener('click',e=>{
      e.stopPropagation();openTaskModal(t);
      document.getElementById('task-status').scrollIntoView({block:'nearest'});
    });
    row.querySelector('.task-source-actions')?.addEventListener('click',openSource);
    if(latestNote){
      const icon=row.querySelector('.note-flag');
      const tip=document.getElementById('latest-note-tip');
      const show=()=>{
        const rect=icon.getBoundingClientRect();
        tip.textContent=latestNote;tip.hidden=false;
        tip.style.left=Math.max(12,Math.min(rect.left,window.innerWidth-tip.offsetWidth-12))+'px';
        tip.style.top=(rect.bottom+tip.offsetHeight+10<window.innerHeight?rect.bottom+6:Math.max(8,rect.top-tip.offsetHeight-6))+'px';
      };
      icon.addEventListener('mouseenter',show);icon.addEventListener('focus',show);
      for(const event of ['mouseleave','blur','click'])icon.addEventListener(event,()=>tip.hidden=true);
    }
    const content=row.querySelector('.content');
    content.tabIndex=0;
    content.setAttribute('role','button');
    content.addEventListener('keydown',e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();openTaskModal(t);}});
    row.addEventListener('click',()=>openTaskModal(t));
    return row;
  }

  function render(){
    clearLocation();
    document.getElementById('latest-note-tip').hidden=true;
    const selector=document.getElementById('task-domain');
    const domain=selector.value;
    const order=orderedSections();
    if(selector.options[1]?.value!==order[0][0]){
      selector.replaceChildren(new Option('All categories','all'),...order.map(([k,v])=>new Option(v,k)));
      selector.value=domain;
    }
    const filter=TASK_SECTIONS.find(([key])=>domain===key)?.[1]||'All';
    const sort={date:'Due Date',priority:'Priority',project:'Project'}[sortMode];
    document.getElementById('work-mode').setAttribute('aria-pressed',String(!personalMode));
    document.getElementById('personal-mode').setAttribute('aria-pressed',String(personalMode));
    document.getElementById('new-category').hidden=!['tasks','categories'].includes(activeTab);
    ui('tag-filters').hidden=!['tasks','today'].includes(activeTab)||!!focusedCategory||!['ssfb','all'].includes(domain);
    if(ui('tag-filters').hidden)ui('stream-filter').value=ui('partner-filter').value='';
    const categoriesView=activeTab==='categories';
    categoryElement('page').hidden=!categoriesView;
    document.getElementById('tasks').hidden=categoriesView;
    if(categoriesView){
      document.getElementById('view-title').textContent='Categories';
      renderCategoryPage();
      return;
    }
    if(focusedCategory){
      renderFocusedCategory();
      return;
    }
    document.getElementById('view-title').textContent=activeTab==='board'?'Board':
      (activeTab==='today'?'Today':'All Tasks')+' by '+sort+' – '+filter;
    if(activeTab==='board'){renderBoard();return;}
    const container=document.getElementById('tasks'), base=tasks.length?tasks:loadCache();
    container.replaceChildren();
    if(!base.length){container.innerHTML='<p class="empty">No tasks loaded yet. Connect to Google to sync.</p>';return;}
    const selected=base.filter(t=>tagMatch(t)&&visibleTask(t)&&matchesTaskSection(t,domain)&&(activeTab!=='today'||isToday(t)));
    ui('tag-total').textContent=selected.length+' task'+(selected.length===1?'':'s');
    const items=selected.sort(compareTasks);
    function groupByProject(rows,target,headingLevel,splitToday,groupTitle=''){
      const buckets=new Map();
      for(const t of rows){
        const p=projectFor(t),key=projectKey(p);
        if(!buckets.has(key))buckets.set(key,{p,rows:[]});
        buckets.get(key).rows.push(t);
      }
      function renderProject(p,rows,projectSection,categoryLevel){
        const categories=new Map();
        for(const task of rows){
          const category=projectCategory(task,p);
          if(!categories.has(category))categories.set(category,[]);
          categories.get(category).push(task);
        }
        projectSection.append(...(categories.get('')||[]).map(task=>taskRow(task)));
        categories.delete('');
        const sequence=taxonomyOrder();
        const index=rows=>Math.min(...assignedCodes(rows[0]).filter(code=>code!==p.code).map(code=>sequence.indexOf(code)));
        for(const [category,categoryTasks] of [...categories].sort((a,b)=>index(a[1])-index(b[1]))){
          const subgroup=document.createElement('div');
          subgroup.className='project-category-group';
          const subheading=document.createElement('h'+categoryLevel);
          subheading.className='project-category';
          subheading.textContent=category;
          if(projectMode())markDestination(subheading,destinationCode(categoryTasks[0]));
          subgroup.append(subheading,...categoryTasks.map(task=>taskRow(task)));
          projectSection.append(subgroup);
        }
      }
      const showSSFB=projectMode()&&['ssfb','all'].includes(domain)&&!ui('stream-filter').value&&!ui('partner-filter').value;
      if(showSSFB)for(const code of taxonomyOrder()){
        if(taxonomyParent[code]==='W-SSFB'&&!buckets.has(code))buckets.set(code,{p:projectFor({tag:code}),rows:[]});
      }
      const projects=[...buckets.values()].sort((a,b)=>compareProjects(a.p,b.p));
      for(const [section,label] of [...orderedSections(),['other','Uncategorized']]){
        const sectionProjects=projects.filter(({p})=>taskSection(p)===section);
        if(!sectionProjects.length)continue;
        const projectSection=document.createElement('section');
        projectSection.className='task-section '+section;
        const showSectionHeading=sortMode!=='priority'||domain==='all';
        if(showSectionHeading){
          const heading=document.createElement('h'+headingLevel);
          heading.className='project-domain';
          heading.textContent=label.toUpperCase();
          if(projectMode())markDestination(heading,TASK_SECTIONS.find(r=>r[0]===section)?.[2]);
          projectSection.append(heading);
        }
        const projectHeadingLevel=headingLevel+(showSectionHeading?1:0);
        const unified=section==='ssfb'&&projectMode();
        const passes=splitToday&&!unified?[true,false]:[null];
        for(const pin of passes)for(const {p,rows} of sectionProjects){
          const remaining=pin===null?rows:rows.filter(task=>isToday(task)===pin);
          if(!remaining.length&&!(showSSFB&&unified))continue;
          if(unified)remaining.sort((a,b)=>Number(isToday(b))-Number(isToday(a)));
          if(unified&&p.code===p.root)categoryNode(projectSection,'h3','No secondary category','project-category');
          const showProject=p.code&&p.code!==p.root;
          if(showProject){
            const projectHeading=document.createElement('h'+projectHeadingLevel);
            projectHeading.className='project-subcategory';
            projectHeading.textContent=p.label;
            setProjectColor(projectHeading,p);
            if(projectMode())markDestination(projectHeading,p.code);
            projectSection.append(projectHeading);
          }
          const nextLevel=projectHeadingLevel+(showProject?1:0);
          renderProject(p,remaining,projectSection,nextLevel);
        }
        target.append(projectSection);
      }
    }
    function renderTaskGroup(title,rows,headingLevel,period=null,priority=null){
      if(!rows.length&&!period&&priority===null)return;
      const section=document.createElement('section');
      section.className='sort-section';
      const heading=document.createElement('h'+headingLevel);
      heading.className='project-domain';
      heading.textContent=title.toUpperCase();
      if(period&&period.start!==null)enableDrop(section,task=>moveDate(task,period));
      if(priority!==null)enableDrop(section,task=>dropPriority(task,priority));
      section.append(heading);
      groupByProject(rows,section,headingLevel+1,title==='Today',title);
      container.append(section);
    }
    function renderDueDates(rows,headingLevel){
      const periods=datePeriods();
      for(const task of rows){
        const due=fixed(task)?nextEvent(task)?.date:task.recurrence?'':normalizeDue(task.due);
        const period=isToday(task)?periods[0]:due?periods.find(p=>p.end&&due<=p.end):periods.at(-1);
        period.rows.push(task);
      }
      for(const period of periods){
        if(period.label==='Later'&&!period.rows.length)continue;
        renderTaskGroup(period.label,period.rows,headingLevel,period);
      }
    }
    function renderSorted(rows,headingLevel=2){
      if(sortMode==='project'||(sortMode==='date'&&activeTab==='today')){
        groupByProject(rows,container,headingLevel,true);
        return;
      }
      if(sortMode==='date'){
        renderDueDates(rows,headingLevel);
        return;
      }
      if(activeTab!=='today'){
        renderTaskGroup('Today',rows.filter(isToday),headingLevel);
        rows=rows.filter(task=>!isToday(task));
      }
      if(sortMode==='priority'){
        for(const [priority,label] of PRIORITY_GROUPS){
          renderTaskGroup(label,rows.filter(task=>priorityValue(task)===priority),headingLevel,null,priority);
        }
        return;
      }
    }
    if(activeTab==='today'){
      const open=items.filter(t=>!completed(t));
      if(open.length)renderSorted(open);
      renderTaskGroup('Completed',items.filter(completed),2);
      if(!open.length){
        const all=document.createElement('button');all.type='button';all.className='view-link';all.textContent='Browse all tasks';
        all.addEventListener('click',()=>{document.getElementById('task-domain').value='all';setTab('tasks');document.getElementById('tab-tasks').focus();});
        container.append(all);
      }
    }else if(items.length||(projectMode()&&domain==='ssfb'&&!ui('stream-filter').value&&!ui('partner-filter').value))renderSorted(items);
    else container.innerHTML='<p class="empty">No tasks match this view.</p>';
  }

  function yearProgressPct(dateStr){if(!dateStr)return null;const d=new Date(dateStr+(dateStr.length===10?'T12:00:00':''));if(Number.isNaN(d.getTime()))return null;const start=new Date(d.getFullYear(),0,1),end=new Date(d.getFullYear(),11,31);return Math.round(((d-start)/(end-start))*100);}
  function renderBoard(){const container=document.getElementById('tasks');container.innerHTML='';const list=board.length?board:JSON.parse(localStorage.getItem(BOARD_CACHE_KEY)||'[]');function card(p){const el=document.createElement('div');el.className='board-card priority-'+(p.priority||'Medium').toLowerCase()+(p.stage==='Untracked'?' untracked':'');const pct=yearProgressPct(p.milestoneDate),category=taxonomyLabel(p.code);el.innerHTML=`<div class="board-head"><span class="board-code">${escapeHtml(category)}</span><span class="board-stage">${escapeHtml(p.stage)}</span></div><div class="board-name">${escapeHtml(shortProjectName(p.name||category||'Untitled project'))}</div>${p.nextUp?`<div class="board-next">${escapeHtml(p.nextUp)}</div>`:''}${pct!==null?`<div class="board-track"><div class="board-marker" style="left:${pct}%"></div></div><div class="board-date">${escapeHtml(p.milestoneDate)}</div>`:''}${p.notes?`<div class="board-notes">${escapeHtml(p.notes)}</div>`:''}`;return el;}
    for(const [,title,root] of [...orderedSections(),['other','Uncategorized','']]){
      const items=list.filter(p=>(rootFor(p.code)||(p.code&&p.domain==='W'?'W-SSFB':p.code&&p.domain==='P'?'P':''))===root&&(boardMode==='all'||p.show));
      if(boardMode==='all'){
        for(const code of taxonomyOrder()){
          if(rootFor(code)!==root||!taxonomyParent[code]||items.some(p=>p.code===code))continue;
          items.push({code,name:taxonomyLabel(code),stage:'Untracked',priority:'Low'});
        }
      }
      const streams=root==='W-SSFB'?tasks.filter(t=>!t.done&&projectFor(t).section==='ssfb'&&t.mainStream):[];
      if(!items.length&&!streams.length)continue;
      categoryNode(container,'div',title,'group-head');
      for(const label of workstreams){
        const matches=streams.filter(t=>t.mainStream===label);
        if(!matches.length)continue;
        const box=categoryNode(container,'details','','stream-card');
        categoryNode(box,'summary',label+' · '+matches.length+' open');
        matches.forEach(t=>{const b=categoryNode(box,'button',t.task);b.type='button';b.onclick=()=>openTaskModal(t);});
      }
      const order={Milestone:0,Active:1,Scoping:2,Waiting:3,'Wrapping up':4,Monitor:5,'On-hold':6,Untracked:7};
      const codes=taxonomyOrder();
      items.sort((a,b)=>(order[a.stage]??5)-(order[b.stage]??5)||codes.indexOf(a.code)-codes.indexOf(b.code));
      items.forEach(p=>container.appendChild(card(p)));
    }
    if(!container.children.length)categoryNode(container,'p','No board data loaded yet.','empty');
  }

  const categoryElement=id=>document.getElementById('category-'+id);
  let categorySaving=false;
  let categoryEdit=null;
  let categoryDrag=null;
  let categoryDrop=null;
  let categoryRenderPending=false;
  let categoryRefreshId=0;
  function categoryPageStatus(message,error=false){
    categoryElement('status').textContent=message;
    categoryElement('status').classList.toggle('error',error);
  }
  function categoryNode(parent,tag,content='',className=''){
    const element=document.createElement(tag);
    element.textContent=content;
    element.className=className;
    parent.append(element);
    return element;
  }
  function categoryButton(parent,label,description,action){
    const button=categoryNode(parent,'button',label,'source-action');
    button.type='button';
    button.setAttribute('aria-label',description);
    button.disabled=categorySaving;
    button.addEventListener('click',action);
    return button;
  }
  function taskCategoryCodes(task,parents){
    const codes=new Set();
    for(const tag of assignedCodes(task)){
      let code=tag;
      while(Object.hasOwn(parents,code)&&!codes.has(code)){
        codes.add(code);
        code=parents[code];
      }
    }
    return codes;
  }
  function categoryTaskCounts(taskList,parents){
    const counts=new Map();
    for(const task of taskList){
      const codes=taskCategoryCodes(task,parents);
      const nestedParents=new Set(Array.from(codes,code=>parents[code]));
      for(const code of codes){
        const count=counts.get(code)||{total:0,open:0,directOpen:0};
        count.total++;
        if(!task.done){
          count.open++;
          if(!nestedParents.has(code))count.directOpen++;
        }
        counts.set(code,count);
      }
    }
    return counts;
  }
  function renderFocusedCategory(){
    document.getElementById('view-title').textContent=taxonomy[focusedCategory]||focusedCategory;
    const container=document.getElementById('tasks');
    container.replaceChildren();
    const back=categoryButton(container,'Back to Categories','Back to Categories',()=>setTab('categories'));
    back.classList.add('category-task-back');
    const secondary=Boolean(taxonomyParent[focusedCategory]&&!taxonomyParent[taxonomyParent[focusedCategory]]);
    const matching=tasks.filter(task=>(secondary||!task.done)&&taskCategoryCodes(task,taxonomyParent).has(focusedCategory));
    if(!matching.length){
      categoryNode(container,'p',secondary?'No tasks in this category.':'No open tasks in this category.','empty');
      return;
    }
    if(!secondary){
      container.append(...matching.sort(compareTasks).map(taskRow));
      return;
    }
    const children=Object.keys(taxonomy).filter(code=>taxonomyParent[code]===focusedCategory);
    const groups=new Map(['',...children].map(code=>[code,[]]));
    for(const task of matching){
      const codes=taskCategoryCodes(task,taxonomyParent);
      groups.get(children.find(code=>codes.has(code))||'').push(task);
    }
    for(const [code,rows] of groups){
      if(!rows.length)continue;
      const group=categoryNode(container,'section');
      if(code||children.length)categoryNode(group,'h2',code?(taxonomy[code]||code):'Unnested tasks','project-category');
      group.append(...rows.sort(compareTasks).map(taskRow));
    }
  }
  const categoryMoves=[];
  function queueCategoryMove(code,target,position){
    const parent=categoryDropParent(code,target,position,taxonomyParent);
    if(!parent||!categoryOnline()){
      categoryPageStatus('Move unavailable. Check your connection and destination.',true);
      renderCategoryPage();
      return;
    }
    categoryRefreshId++;
    const keys=Object.keys(taxonomy).filter(k=>k!==code);
    const anchor=position==='inside'?keys.filter(k=>taxonomyParent[k]===parent).at(-1)||target:target;
    keys.splice(keys.indexOf(anchor)+(position==='before'?0:1),0,code);
    taxonomy=Object.fromEntries(keys.map(k=>[k,taxonomy[k]]));
    taxonomyParent={...taxonomyParent,[code]:parent};
    categoryMoves.push({code,target,position});
    renderCategoryPage();
    categoryPageStatus('Saving category moves…');
    if(categoryMoves.length===1)saveCategoryMoves();
  }
  async function saveCategoryMoves(){
    try{
      while(categoryMoves.length){
        const {code,target,position}=categoryMoves[0];
        const saved=await moveCategory(code,target,position);
        categoryMoves.shift();
        if(!categoryMoves.length){
          cacheCategories(saved);
          categoryPageStatus('Category moved.');
        }
      }
    }catch(error){
      categorySaving=true;
      categoryMoves.length=0;
      try{cacheCategories(await readCategories());}
      catch{const old=loadTaxonomyCache();taxonomy=old.labels||{};taxonomyParent=old.parents||{};}
      categorySaving=false;
      categoryPageStatus('Could not confirm all moves. '+error.message,true);
    }
    if(activeTab==='categories')renderCategoryPage();
  }
  function clearCategoryDrop(){
    categoryDrop?.row.classList.remove('category-drop-before','category-drop-after','category-drop-inside');
    categoryDrop=null;
  }
  function dragCategory(event,handle,code){
    if(categorySaving||categoryDrag||event.button!==0)return;
    categoryDrag={handle,code,pointer:event.pointerId,started:false,x:event.clientX,y:event.clientY,frame:0,parents:{...taxonomyParent}};
    event.preventDefault();
    try{handle.setPointerCapture(event.pointerId);}catch{}
    const controller=new AbortController();
    categoryDrag.controller=controller;
    const options={capture:true,signal:controller.signal};
    window.addEventListener('pointermove',categoryDragMove,options);
    window.addEventListener('pointerup',e=>finishCategoryDrag(e,true),options);
    window.addEventListener('pointercancel',e=>finishCategoryDrag(e,false),options);
    window.addEventListener('blur',()=>finishCategoryDrag(event,false),options);
  }
  function categoryDropAtPoint(x,y,drag){
    let row=document.elementFromPoint(x,y)?.closest('[data-category-code]');
    if(!row){
      let nearest=11;
      for(const candidate of categoryElement('tree').querySelectorAll('[data-category-code]')){
        const box=candidate.getBoundingClientRect();
        const distance=Math.max(0,box.top-y,y-box.bottom);
        if(x>=box.left-48&&x<=box.right+12&&distance<nearest){
          row=candidate;
          nearest=distance;
        }
      }
    }
    if(!row)return null;
    const target=row.dataset.categoryCode;
    const bounds=row.getBoundingClientRect();
    const edge=y<bounds.top+bounds.height/2?'before':'after';
    const parent=drag.parents[target];
    const secondary=parent&&!drag.parents[parent];
    const inset=Math.min(7,bounds.height/5);
    const center=y>=bounds.top+inset&&y<=bounds.bottom-inset;
    const canNest=(secondary||!parent)&&categoryDropParent(drag.code,target,'inside',drag.parents);
    const position=canNest&&(center||!parent)?'inside':edge;
    return categoryDropParent(drag.code,target,position,drag.parents)?{row,target,position,x,y}:null;
  }
  function updateCategoryDrop(){
    const next=categoryDropAtPoint(categoryDrag.x,categoryDrag.y,categoryDrag);
    if(categoryDrop?.row===next?.row&&categoryDrop?.position===next?.position){
      categoryDrop=next;
      return;
    }
    clearCategoryDrop();
    if(!next)return;
    next.row.classList.add('category-drop-'+next.position);
    categoryDrop=next;
  }
  function scrollCategoryDrag(){
    if(!categoryDrag?.started)return;
    const {y}=categoryDrag;
    const edge=44;
    const delta=y<edge?-10:y>window.innerHeight-edge?10:0;
    if(delta){
      const before=window.scrollY;
      window.scrollBy(0,delta);
      if(before!==window.scrollY)updateCategoryDrop();
    }
    categoryDrag.frame=requestAnimationFrame(scrollCategoryDrag);
  }
  function categoryDragMove(event){
    if(categoryDrag?.pointer!==event.pointerId)return;
    if(!categoryDrag.started){
      if(Math.hypot(event.clientX-categoryDrag.x,event.clientY-categoryDrag.y)<5)return;
      categoryDrag.started=true;
      categoryDrag.handle.closest('.category-row')?.classList.add('category-drag-source');
      categoryDrag.frame=requestAnimationFrame(scrollCategoryDrag);
    }
    categoryDrag.x=event.clientX;
    categoryDrag.y=event.clientY;
    updateCategoryDrop();
  }
  function finishCategoryDrag(event,apply){
    if(categoryDrag?.pointer!==event.pointerId)return;
    const {code,handle,frame,started}=categoryDrag;
    let drop=null;
    if(apply&&(started||Math.hypot(event.clientX-categoryDrag.x,event.clientY-categoryDrag.y)>=5)){
      const x=event.clientX,y=event.clientY;
      const last=categoryDrop;
      const nearby=last&&Math.hypot(x-last.x,y-last.y)<=8;
      drop=nearby?last:categoryDropAtPoint(x,y,categoryDrag);
    }
    categoryDrag.controller.abort();
    categoryDrag=null;
    cancelAnimationFrame(frame);
    handle.closest('.category-row')?.classList.remove('category-drag-source');
    clearCategoryDrop();
    if(drop)queueCategoryMove(code,drop.target,drop.position);
    else if(categoryRenderPending&&activeTab==='categories')renderCategoryPage();
  }
  function openCategoryActions(code,canChangeStructure){
    const dialog=categoryElement('actions');
    if(categorySaving||categoryMoves.length||dialog.open)return;
    categoryElement('actions-title').textContent='Edit '+(taxonomy[code]||code);
    const buttons=categoryElement('action-buttons');
    buttons.replaceChildren();
    const actions=canChangeStructure?['Rename','Merge','Delete']:['Rename'];
    for(const label of actions){
      const button=categoryButton(buttons,label,label,()=>{
        dialog.close();
        openCategoryDialog(label.toLowerCase(),code);
      });
      if(label==='Delete')button.classList.add('category-delete-option');
    }
    categoryButton(buttons,'Cancel','Cancel',()=>dialog.close());
    dialog.showModal();
  }
  function secondaryCategoryHues(siblings){
    const hues=siblings.map(code=>projectHue(projectFor({tag:code})));
    const assigned=[];
    const separated=(a,b)=>b===undefined||Math.min(Math.abs(a-b),360-Math.abs(a-b))>=20;
    for(const [index,hue] of hues.entries()){
      const choices=[0,41,-41,83,-83,125].map(offset=>(hue+offset+360)%360);
      assigned.push(choices.find(candidate=>separated(candidate,assigned.at(-1))&&separated(candidate,hues[index+1]))??hue);
    }
    return assigned;
  }
  function renderCategoryPage(){
    if(categoryDrag){categoryRenderPending=true;return;}
    categoryRenderPending=false;
    const container=categoryElement('tree');
    container.replaceChildren();
    const codes=Object.keys(taxonomy);
    if(!codes.length){categoryNode(container,'p','Connect to Google to load your categories.','empty');return;}
    const counts=categoryTaskCounts(tasks,taxonomyParent);
    const rendered=new Set();
    function renderTree(parent,siblings,parentCode,depth=0){
      const list=categoryNode(parent,'ul','','category-branches');
      list.dataset.depth=String(depth);
      list.setAttribute('aria-label',parentCode?taxonomy[parentCode]:'Category hierarchy');
      const hues=depth===1?secondaryCategoryHues(siblings):[];
      siblings.forEach((code,index)=>{
        if(rendered.has(code))return;
        rendered.add(code);
        const item=categoryNode(list,'li');
        const project=projectFor({tag:code});
        if(depth===0)item.classList.add('category-panel',taskSection(project));
        const row=categoryNode(item,'div','','category-row');
        row.dataset.categoryCode=code;
        row.dataset.categoryParent=parentCode;
        const name=taxonomy[code]||code;
        if(parentCode){
          const handle=categoryNode(row,'span','','category-handle');
          handle.setAttribute('aria-hidden','true');
          handle.title='Drop on the center to nest or on the top or bottom edge to reorder';
          handle.addEventListener('pointerdown',event=>dragCategory(event,handle,code));
          handle.addEventListener('contextmenu',e=>e.preventDefault());
        }
        const headingStyle=depth===0?'project-domain':depth===1?'project-subcategory':'project-category';
        const band=depth===1?categoryNode(row,'div','','category-band '+headingStyle):row;
        if(depth===1)band.style.setProperty('--project-hue',hues[index]);
        const summary=categoryNode(band,'div','','category-summary'+(depth===1?'':' '+headingStyle));
        categoryNode(summary,'h'+Math.min(depth+2,6),name,'category-name');
        const shown=counts.get(code)?.directOpen||0;
        if(shown>0){
          const description=(depth===1?'Show all tasks in ':'Show open tasks in ')+name+
            ', including subcategories ('+shown+' open directly in this category)';
          const count=categoryButton(summary,String(shown),description,()=>setTab('tasks',code));
          count.className='category-count';
          count.title=description;
          count.dataset.wide=String(shown>=100);
        }
        const controls=categoryNode(band,'div','','category-buttons');
        const stages=new Set(board.filter(p=>p.show&&p.code.trim()===code&&p.stage.trim()&&p.stage.trim().toLowerCase()!=='untracked').map(p=>p.stage.trim()));
        for(const stage of stages){
          const tag=categoryButton(controls,stage,name+' · '+stage+' — Open Board, Tracked Only',()=>{
            boardMode='tracked';
            document.getElementById('board-tracked').classList.add('active');
            document.getElementById('board-all').classList.remove('active');
            setTab('board');
            document.getElementById('board-tracked').focus();
            window.scrollTo(0,0);
          });
          tag.className='board-stage';
        }
        if(depth>0){
          const edit=categoryButton(controls,'Edit','Edit '+name,()=>openCategoryActions(code,true));
          edit.disabled=categorySaving||categoryMoves.length>0;
          edit.setAttribute('aria-haspopup','dialog');
        }
        const children=codes.filter(child=>taxonomyParent[child]===code);
        if(children.length)renderTree(item,children,code,depth+1);
      });
    }
    const roots=codes.filter(code=>!taxonomyParent[code]||!codes.includes(taxonomyParent[code]));
    const order=orderedSections().map(r=>r[2]);
    renderTree(container,roots.sort((a,b)=>order.indexOf(a)-order.indexOf(b)),'');
  }
  async function refreshCategoryPage(){
    if(!categoryOnline()||categorySaving||categoryMoves.length)return;
    const request=++categoryRefreshId;
    try{
      const [categories]=await Promise.all([readCategories(),fetchBoard()]);
      if(request!==categoryRefreshId)return;
      cacheCategories(categories);
      if(activeTab==='categories')renderCategoryPage();
    }catch(error){if(request===categoryRefreshId)categoryPageStatus(error.message,true);}
  }
  function categoryDialogStatus(message,error=false){
    categoryElement('feedback').textContent=message;
    categoryElement('feedback').classList.toggle('error',error);
  }
  async function runCategoryChange(message,change,dialog=false){
    if(categorySaving)return;
    if(!categoryOnline()){
      (dialog?categoryDialogStatus:categoryPageStatus)('Connect to Google to make category changes.',true);
      return;
    }
    categorySaving=true;
    categoryRefreshId++;
    const controls=categoryElement('form').querySelectorAll('input, select, button');
    controls.forEach(control=>control.disabled=true);
    if(!dialog)renderCategoryPage();
    (dialog?categoryDialogStatus:categoryPageStatus)('Saving to Sheets…');
    try{
      await change();
      if(dialog)categoryElement('dialog').close();
      categoryPageStatus(message);
      await Promise.all([fetchBoard(),fetchTasks()]);
    }catch(error){
      (dialog?categoryDialogStatus:categoryPageStatus)(error.message,true);
      try{cacheCategories(await readCategories());}catch{}
    }finally{
      categorySaving=false;
      controls.forEach(control=>control.disabled=false);
      if(activeTab==='categories')renderCategoryPage();
    }
  }
  async function openCategoryDialog(action,code){
    if(categorySaving||categoryElement('dialog').open)return;
    if(!categoryOnline()){categoryPageStatus('Connect to Google to edit your categories.',true);return;}
    try{
      const categories=await readCategories();
      if(activeTab!=='categories'||categoryElement('dialog').open)return;
      const source=categories.find(category=>category.code===code);
      if(!source)throw new Error('This category no longer exists.');
      categoryEdit={action,source,categories,review:null};
      const rename=action==='rename';
      const verb=rename?'Rename':action==='merge'?'Merge':'Delete';
      categoryElement('dialog-title').textContent=verb+' '+source.label;
      categoryElement('rename-field').hidden=!rename;
      categoryElement('destination-field').hidden=rename;
      categoryElement('new-label').value=source.label;
      const destination=categoryElement('destination');
      destination.replaceChildren(new Option('Choose a category',''));
      if(action==='delete')destination.append(new Option('No category','__none__'));
      for(const category of categories){
        if(categoryDestination(categories,source,category.code))destination.append(new Option(categoryPath(category.code).map(taxonomyLabel).join(' › '),category.code));
      }
      categoryElement('confirm').textContent=rename?'Save name':'Review changes';
      categoryDialogStatus('');
      categoryElement('dialog').showModal();
      (rename?categoryElement('new-label'):destination).focus();
    }catch(error){categoryPageStatus(error.message,true);}
  }
  function resetCategoryReview(){
    if(!categoryEdit)return;
    categoryEdit.review=null;
    categoryElement('confirm').textContent='Review changes';
    categoryDialogStatus('');
  }
  async function submitCategoryDialog(event){
    event.preventDefault();
    const edit=categoryEdit;
    if(!edit||categorySaving)return;
    if(edit.action==='rename'){
      const label=categoryElement('new-label').value.trim();
      if(!label){categoryDialogStatus('Enter a category name.',true);return;}
      await runCategoryChange('Category renamed.',()=>renameCategory(edit.source,label),true);
      return;
    }
    const selected=categoryElement('destination').value;
    if(!selected){categoryDialogStatus('Choose a destination.',true);return;}
    const destination=selected==='__none__'?'':selected;
    if(edit.review){
      const reviewed=edit.review;
      resetCategoryReview();
      const message=edit.action==='merge'?'Categories merged.':'Category deleted.';
      await runCategoryChange(message,()=>removeCategory(edit.source.code,destination,reviewed.categories,reviewed.references),true);
      return;
    }
    categoryDialogStatus('Checking category assignments…');
    try{
      const [categories,references]=await Promise.all([readCategories(),categoryReferences(edit.source.code,destination)]);
      if(categoryEdit!==edit||categoryElement('destination').value!==selected)return;
      const source=categories.find(category=>category.code===edit.source.code);
      if(!source)throw new Error('This category no longer exists.');
      const target=destination?categoryDestination(categories,source,destination):null;
      if(destination&&!target)throw new Error('The destination changed. Reopen this category and choose again.');
      const children=categories.filter(category=>category.parent===source.code).length;
      const parent=categories.find(category=>category.code===source.parent)?.label||source.parent;
      const [tasks,programs]=references.map(sheet=>sheet.items.length);
      const assignment=target?'Move to '+target.label:'Remove this category assignment';
      const nesting=children?' Move '+children+' direct subcategories under '+(target?.label||parent)+'.':'';
      categoryDialogStatus(assignment+' for '+tasks+' tasks and '+programs+' programs.'+nesting);
      edit.review={categories,references};
      categoryElement('confirm').textContent=edit.action==='merge'?'Merge categories':'Delete category';
    }catch(error){categoryDialogStatus(error.message,true);}
  }

  function setTab(tab,category=''){
    activeTab=tab;
    focusedCategory=tab==='tasks'?category:'';
    if(tab==='today'||tab==='tasks'){sortMode=focusedCategory?'project':sortByView[tab];document.getElementById('task-sort').value=sortMode;}
    for(const name of ['today','tasks','board','categories']){
      const button=document.getElementById('tab-'+name);
      button.classList.toggle('active',tab===name);
      button.setAttribute('aria-pressed',String(tab===name));
    }
    document.getElementById('sort-controls').style.display=!focusedCategory&&(tab==='today'||tab==='tasks')?'flex':'none';
    document.getElementById('board-controls').style.display=tab==='board'?'flex':'none';
    document.getElementById('add-task').hidden=tab==='categories';
    updateUndo();
    render();
    if(focusedCategory){
      const heading=document.getElementById('view-title');
      heading.tabIndex=-1;
      heading.focus();
    }
    if(tab==='categories')refreshCategoryPage();
  }

  function bindEvents(){
    initExtras();
    markDestination(document.getElementById('move-anywhere'),'choose');
    document.getElementById('work-mode').onclick=()=>setOrderMode(false);
    document.getElementById('personal-mode').onclick=()=>setOrderMode(true);
    document.getElementById('new-category').onclick=()=>openAssignment();
    document.getElementById('assignment-cancel').onclick=()=>document.getElementById('assignment').close();
    document.getElementById('assignment-form').onsubmit=saveAssignment;
    document.getElementById('show-task').addEventListener('click',showLastTask);
    document.getElementById('undo-task').addEventListener('click',undoLast);
    document.addEventListener('keydown',e=>{
      if(!lastAction||e.defaultPrevented||e.shiftKey||e.altKey||!(e.metaKey||e.ctrlKey)||e.key.toLowerCase()!=='z')return;
      if(activeTab==='categories'||detailTask||addingTask||e.target.isContentEditable||e.target.closest('dialog,textarea,select,input:not([type=checkbox])'))return;
      e.preventDefault();
      if(!e.repeat)undoLast();
    });
    setInterval(refreshDay,30000);
    document.addEventListener('visibilitychange',()=>{if(!document.hidden)refreshDay();});
    window.addEventListener('pageshow',refreshDay);
    document.getElementById('connect-btn').addEventListener('click',connect);
    document.getElementById('add-task').addEventListener('click',openAddTask);
    for(const name of ['today','tasks','board','categories']) document.getElementById('tab-'+name).addEventListener('click',()=>setTab(name));
    categoryElement('form').addEventListener('submit',submitCategoryDialog);
    categoryElement('destination').addEventListener('change',resetCategoryReview);
    categoryElement('cancel').addEventListener('click',()=>categoryElement('dialog').close());
    categoryElement('dialog').addEventListener('cancel',event=>{if(categorySaving)event.preventDefault();});
    categoryElement('dialog').addEventListener('close',()=>{categoryEdit=null;});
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
    document.getElementById('task-modal-close').addEventListener('click',closeTaskModal);
    const check=document.getElementById('delete-check');
    document.getElementById('task-delete').addEventListener('click',()=>{
      if(!detailTask||addingTask||detailSaving)return;
      document.getElementById('delete-question').textContent='Delete “'+detailTask.task+'”?'+(detailTask.recurrence?' This removes the recurring task. Past completions are kept.':'');
      check.showModal();
    });
    check.addEventListener('keydown',event=>event.stopPropagation());
    document.getElementById('keep-task').addEventListener('click',()=>check.close());
    document.getElementById('confirm-delete').addEventListener('click',deleteTask);
    document.getElementById('task-complete').addEventListener('click',()=>saveTaskDetails(false,true));
    document.getElementById('task-accept').addEventListener('click',()=>saveTaskDetails(true));
    document.getElementById('task-details-cancel').addEventListener('click',closeTaskModal);
    document.getElementById('task-modal').addEventListener('click',e=>{if(e.target.id==='task-modal')closeTaskModal();});
    document.getElementById('task-modal-edit').addEventListener('submit',e=>{
      e.preventDefault();
      const save=addingTask?submitNewTask():saveTaskDetails();
      save.catch(error=>{setDetailSaving(false);modalFeedback('Could not save. '+error.message,true);});
    });
    taskPrimarySelect().addEventListener('change',()=>{
      const primary=taskPrimarySelect().value;
      refreshSecondaryOptions(taskCategoryDraft?.primary===primary?taskCategoryDraft.secondary:'');paintTags();
    });
    document.getElementById('generate-suggestion').addEventListener('click',generateSuggestion);
    document.getElementById('clear-suggestion').addEventListener('click',clearSuggestion);
    document.getElementById('clear-status').addEventListener('click',clearStatusUpdates);
    document.getElementById('task-modal-prompt').addEventListener('input',updateClearSuggestionButton);
    document.getElementById('new-note-update').addEventListener('click',addNoteUpdate);
    document.getElementById('task-source-url').addEventListener('input',renderSources);
    document.getElementById('task-source-links').addEventListener('click',openSource);
    const hideTip=()=>document.getElementById('latest-note-tip').hidden=true;
    window.addEventListener('scroll',hideTip,{passive:true});
    document.addEventListener('keydown',e=>{if(e.key==='Escape')hideTip();});
    const notesReader=document.getElementById('task-notes-reader');
    notesReader.addEventListener('click',e=>{if(!e.target.closest('a'))editNotesInPlace();});
    notesReader.addEventListener('keydown',e=>{
      if(e.target===notesReader&&(e.key==='Enter'||e.key===' ')){
        e.preventDefault();
        editNotesInPlace();
      }
    });
    document.addEventListener('keydown',event=>{if(event.key==='Escape'&&(addingTask||detailTask)&&!detailSaving)closeTaskModal();});
  }

  function boot(){injectShell();tasks=loadCache();recurringCompletions=loadRecurringCache();const c=loadTaxonomyCache();taxonomy=c.labels||{};taxonomyParent=c.parents||{};board=JSON.parse(localStorage.getItem(BOARD_CACHE_KEY)||'[]');render();bindEvents();if(typeof google==='undefined'||!google.accounts?.oauth2)setStatus('Google sign-in library did not load. Refresh when online.');else initAuth();}

  window.addEventListener('online',()=>{setStatus('Back online, syncing…');if(accessToken)Promise.all([fetchTaxonomy(),fetchBoard(),fetchRecurringCompletions()]).then(fetchTasks);});window.addEventListener('offline',()=>setStatus('Offline — showing cached data.'));
  if('serviceWorker'in navigator)window.addEventListener('load',()=>navigator.serviceWorker.register('./service-worker.js',{updateViaCache:'none'}).then(reg=>reg.update()).catch(()=>{}));
  window.addEventListener('load',boot);
})();
