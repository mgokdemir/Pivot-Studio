/*!
 * Pivot Stüdyo v1.5.1 — bağımlılıksız pivot tablo ve grafik kütüphanesi
 * Excel (.xlsx), CSV, JSON ve web servislerinden veri; sürükle-bırak rapor; tablo ve grafik.
 * Kullanım: const pv = PivotStudyo.create(document.getElementById('rapor'), { data: [...] });
 */
(function(global,factory){
  if(typeof define==='function'&&define.amd)define([],factory);
  else if(typeof module==='object'&&module.exports)module.exports=factory();
  else global.PivotStudyo=factory();
})(typeof self!=='undefined'?self:this,function(){
'use strict';
const VERSION='1.5.1';
const CSS=`.pvs{
  color-scheme:light;
  --bg:#f4f6f9;--surface:#fff;--soft:#f7f9fb;--hover:#eef2f7;--line:#e3e7ee;--line2:#eef1f5;--dash:#cfd6e0;
  --text:#1d2430;--text2:#394250;--muted:#5b6575;--faint:#8a93a3;
  --accent:#257de0;--accent-h:#1f6fc9;--accent-soft:#e8f1fc;--accent-ink:#1757ac;--accent-line:#c9ddf6;
  --danger:#d9363e;--danger-soft:#fdecec;--neg:#c0392b;--ok:#007a62;
  --gt:#eef3fa;--gt2:#e4ecf7;--tdate-bg:#fff1e8;--tdate-fg:#b4501b;--tcount-bg:#e6f7f2;
  --tipbg:#1d2430;--overlay:rgba(255,255,255,.6);--head-bg:#fff;--head-text:#1d2430;--head-muted:#5b6575;
  --z-filt:#8a93a3;--z-cols:#f47230;--z-rows:#00a888;--z-vals:#257de0;--calc-fg:#5b3fd0;
}
.pvs,.pvs *{box-sizing:border-box}
.pvs{position:relative;display:flex;flex-direction:column;height:100%;min-height:0;text-align:left;margin:0;font:13px/1.45 "Segoe UI",system-ui,-apple-system,Roboto,Arial,sans-serif;color:var(--text);background:var(--bg);overflow:hidden}
.pvs button,.pvs input,.pvs select,.pvs textarea{font:inherit;color:inherit}
.pvs button{cursor:pointer}
.pvs header{flex:none;height:52px;display:flex;align-items:center;gap:10px;padding:0 14px;background:var(--head-bg);color:var(--head-text);border-bottom:1px solid var(--line)}
.pvs .brand{display:flex;align-items:center;gap:8px;font-weight:700;font-size:15px;letter-spacing:.2px;white-space:nowrap}
.pvs .ds{color:var(--head-muted);font-size:12px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;min-width:0;padding-left:10px;border-left:1px solid var(--line)}
.pvs .ds b{color:var(--head-text);font-weight:600}
.pvs .sp{flex:1}
.pvs .btn{border:1px solid var(--line);background:var(--surface);border-radius:8px;padding:6px 12px;white-space:nowrap;display:inline-flex;align-items:center;gap:6px}
.pvs .btn:hover{border-color:var(--dash);background:var(--soft)}
.pvs .btn.pri{background:var(--accent);border-color:var(--accent);color:#fff}
.pvs .btn.pri:hover{background:var(--accent-h)}
.pvs .btn.ghost{border-color:transparent;background:transparent}
.pvs .btn.ghost:hover{background:var(--hover)}
.pvs .btn:disabled{opacity:.45;cursor:default}
.pvs .app{display:grid;grid-template-columns:310px minmax(0,1fr);flex:1;min-height:0}
.pvs aside{display:flex;flex-direction:column;min-height:0;background:var(--surface);border-right:1px solid var(--line)}
.pvs .sec-h{display:flex;align-items:center;gap:8px;padding:10px 12px 8px;font-weight:600}
.pvs .sec-h input{flex:1;min-width:0;border:1px solid var(--line);border-radius:7px;padding:5px 8px;font-weight:400;font-size:12px}
.pvs .flist{flex:1;overflow:auto;padding:0 8px 8px;min-height:120px}
.pvs .fld{display:flex;align-items:center;gap:8px;padding:5px 6px;border-radius:7px;cursor:grab;user-select:none}
.pvs .fld:hover{background:var(--hover)}
.pvs .fld.used .fn{font-weight:600}
.pvs .fld .fn{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.pvs .ft{flex:none;font-size:10px;font-weight:700;width:30px;text-align:center;border-radius:5px;padding:1px 0;letter-spacing:.2px}
.pvs .t-number{background:var(--accent-soft);color:var(--accent-ink)}
.pvs .t-text{background:var(--hover);color:var(--muted)}
.pvs .t-date{background:var(--tdate-bg);color:var(--tdate-fg)}
.pvs .t-count{background:var(--tcount-bg);color:var(--ok)}
.pvs .fld .fdot{width:6px;height:6px;border-radius:50%;background:var(--accent);flex:none}
.pvs .zones{display:grid;grid-template-columns:1fr;gap:8px;padding:10px;border-top:1px solid var(--line);background:var(--soft);max-height:45%;overflow:auto}
.pvs .zone{border:1px dashed var(--dash);border-radius:9px;background:var(--surface);min-height:96px;display:flex;flex-direction:column;transition:border-color .12s,background .12s}
.pvs .zone.over{border-color:var(--accent);background:var(--accent-soft)}
.pvs .zh{font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.5px;color:var(--muted);padding:6px 8px 4px;display:flex;align-items:center;gap:6px}
.pvs .zh i{width:8px;height:8px;border-radius:2px;display:inline-block}
.pvs .chips{flex:1;padding:2px 6px 6px;display:flex;flex-direction:column;gap:4px}
.pvs .zempty{color:var(--faint);font-size:11px;padding:2px 4px}
.pvs .chip{display:flex;align-items:center;gap:4px;padding:4px 4px 4px 8px;border-radius:7px;background:var(--hover);border:1px solid transparent;cursor:grab;user-select:none;font-size:12px;position:relative}
.pvs .chip:hover{border-color:var(--dash)}
.pvs .chip .cn{flex:1;min-width:0;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.pvs .chip .cb{font-size:10px;color:var(--muted);white-space:nowrap}
.pvs .chip .cf{color:var(--accent);font-size:11px}
.pvs .chip .cx{border:0;background:none;color:var(--faint);padding:0 4px;font-size:14px;line-height:1;border-radius:4px}
.pvs .chip .cx:hover{color:var(--danger);background:var(--danger-soft)}
.pvs .chip.ins-before::before{content:"";position:absolute;left:0;right:0;top:-3px;height:2px;background:var(--accent);border-radius:2px}
.pvs .chips.ins-end::after{content:"";height:2px;background:var(--accent);border-radius:2px}
.pvs .zone[data-z=filt] .chip{border-left:3px solid var(--z-filt)}
.pvs .zone[data-z=cols] .chip{border-left:3px solid var(--z-cols)}
.pvs .zone[data-z=rows] .chip{border-left:3px solid var(--z-rows)}
.pvs .zone[data-z=vals] .chip{border-left:3px solid var(--z-vals)}
.pvs main{display:flex;flex-direction:column;min-width:0;min-height:0}
.pvs .toolbar{display:flex;align-items:center;gap:10px;flex-wrap:wrap;padding:8px 14px;background:var(--surface);border-bottom:1px solid var(--line)}
.pvs .seg{display:inline-flex;background:var(--hover);border-radius:8px;padding:2px}
.pvs .seg button{border:0;background:none;padding:5px 12px;border-radius:6px;color:var(--muted)}
.pvs .seg button.on{background:var(--surface);color:var(--text);font-weight:600;box-shadow:0 1px 2px rgba(0,0,0,.08)}
.pvs .opts{display:flex;align-items:center;gap:12px;flex-wrap:wrap;font-size:12px;color:var(--muted)}
.pvs .opts label{display:inline-flex;align-items:center;gap:5px;cursor:pointer;white-space:nowrap}
.pvs .opts select{border:1px solid var(--line);border-radius:6px;padding:3px 6px;background:var(--surface);font-size:12px}
.pvs .pv{flex:1;min-height:0;display:grid;grid-template-columns:200px minmax(0,1fr);grid-template-rows:auto minmax(0,1fr)}
.pvs .pv-corner{display:flex;align-items:center;justify-content:center;border-right:1px solid var(--line);border-bottom:1px solid var(--line);background:var(--soft);padding:6px}
.pvs .pv-corner .btn{font-size:12px;padding:5px 8px}
.pvs .pv .zone{border-radius:0;border:0;background:var(--soft);min-height:0}
.pvs .pv .zone.over{background:var(--accent-soft);box-shadow:inset 0 0 0 2px var(--accent)}
.pvs .zone.hz{flex-direction:row;align-items:center;border-bottom:1px solid var(--line);padding:6px 10px;gap:8px;min-height:48px}
.pvs .zone.hz .zh{padding:0;flex:none}
.pvs .zone.hz .chips{flex-direction:row;flex-wrap:wrap;align-items:center;padding:0;gap:6px;min-height:30px}
.pvs .zone.hz .chip{max-width:240px}
.pvs .zone.hz .chip.ins-before::before{left:-5px;right:auto;top:2px;bottom:2px;width:2px;height:auto}
.pvs .zone.hz .chips.ins-end::after{width:2px;height:24px;flex:none}
.pvs .zone.vt{border-right:1px solid var(--line);padding:8px 6px;overflow:auto}
.pvs .zone.vt .zh{padding:2px 4px 8px}
.pvs .zone .zempty{border:1px dashed var(--dash);border-radius:8px;padding:8px 10px;color:var(--faint);font-size:11.5px}
.pvs .zone.hz .zempty{padding:5px 10px}
.pvs .pv.raw{grid-template-columns:minmax(0,1fr);grid-template-rows:minmax(0,1fr)}
.pvs .pv.raw>.zone,.pvs .pv.raw>.pv-corner{display:none}
.pvs .out{overflow:auto;padding:16px;min-height:0;min-width:0}
.pvs .fbar{display:flex;flex-wrap:wrap;align-items:center;gap:6px;padding:7px 14px;background:var(--soft);border-bottom:1px solid var(--line);font-size:12px;color:var(--muted)}
.pvs .fbar[hidden]{display:none}
.pvs .fchip{display:inline-flex;align-items:center;gap:6px;background:var(--accent-soft);color:var(--accent-ink);border:1px solid var(--accent-line);border-radius:999px;padding:3px 4px 3px 10px;cursor:pointer}
.pvs .fchip:hover{border-color:var(--accent)}
.pvs .fchip button{border:0;background:none;color:var(--accent-ink);font-size:14px;line-height:1;padding:0 5px;border-radius:999px}
.pvs .fchip button:hover{background:var(--accent-line)}
.pvs .ffb{flex:none;border:0;background:none;padding:2px 4px;border-radius:5px;color:var(--faint);opacity:0;display:inline-flex}
.pvs .fld:hover .ffb,.pvs .ffb.on{opacity:1}
.pvs .ffb:hover{background:var(--accent-line);color:var(--accent)}
.pvs .ffb.on{color:var(--accent)}
.pvs .status{padding:5px 14px;font-size:11px;color:var(--faint);border-top:1px solid var(--line);background:var(--surface);white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.pvs .ptw{display:inline-block;min-width:100%;}
.pvs table.pt{border-collapse:separate;border-spacing:0;background:var(--surface);border:1px solid var(--line);border-radius:10px;font-variant-numeric:tabular-nums;font-size:12.5px}
.pvs table.pt thead{position:sticky;top:-16px;z-index:2}
.pvs table.pt th,.pvs table.pt td{padding:6px 10px;border-bottom:1px solid var(--line2);border-right:1px solid var(--line2);white-space:nowrap}
.pvs table.pt thead th{background:var(--soft);font-weight:600;color:var(--text2);text-align:center;border-bottom:1px solid var(--line)}
.pvs table.pt thead th.rh{text-align:left}
.pvs table.pt thead th.vh{text-align:right}
.pvs table.pt th.rl{text-align:left;font-weight:500;background:var(--surface);vertical-align:top}
.pvs table.pt th.grp{font-weight:600}
.pvs table.pt td{text-align:right;cursor:pointer}
.pvs table.pt td:hover{outline:2px solid var(--accent);outline-offset:-2px}
.pvs table.pt tr.sub th,.pvs table.pt tr.sub td{background:var(--soft);font-weight:600}
.pvs table.pt tr.gt th,.pvs table.pt tr.gt td{background:var(--gt);font-weight:700;border-top:1px solid var(--line)}
.pvs table.pt td.tc,.pvs table.pt th.tc{background:var(--soft);font-weight:600}
.pvs table.pt tr.gt td.tc{background:var(--gt2)}
.pvs .tg{display:inline-block;width:16px;color:var(--muted);cursor:pointer;font-size:10px;user-select:none}
.pvs .tg:hover{color:var(--accent)}
.pvs .neg{color:var(--neg)}
.pvs .note{font-size:12px;color:var(--muted);margin:8px 2px}
.pvs table.raw{border-collapse:collapse;background:var(--surface);font-size:12px;border:1px solid var(--line)}
.pvs table.raw th{position:sticky;top:-16px;background:var(--soft);text-align:left;font-weight:600;z-index:1}
.pvs table.raw th,.pvs table.raw td{padding:5px 10px;border-bottom:1px solid var(--line2);white-space:nowrap;max-width:320px;overflow:hidden;text-overflow:ellipsis}
.pvs table.raw td.n{text-align:right;font-variant-numeric:tabular-nums}
.pvs .chartCard{background:var(--surface);border:1px solid var(--line);border-radius:12px;padding:14px 16px}
.pvs .chartCard svg{display:block}
.pvs .chartCard .lg:hover text{text-decoration:underline}
.pvs .mk{transition:opacity .1s}
.pvs .mk:hover{opacity:.82}
.pvs-tip{position:fixed;z-index:2300;pointer-events:none;background:var(--tipbg);color:#fff;border-radius:8px;padding:8px 10px;font-size:12px;box-shadow:0 6px 20px rgba(0,0,0,.18);max-width:340px}
.pvs-tip b{display:block;margin-bottom:4px}
.pvs-tip .r{display:flex;align-items:center;gap:6px;white-space:nowrap}
.pvs-tip .r i{width:9px;height:9px;border-radius:2px;flex:none}
.pvs-tip .r span{flex:1;overflow:hidden;text-overflow:ellipsis}
.pvs-tip .r em{font-style:normal;font-weight:600;margin-left:10px}
.pvs .empty{max-width:760px;margin:40px auto;text-align:center;color:var(--muted)}
.pvs .empty h2{color:var(--text);margin:10px 0 6px;font-size:20px}
.pvs .cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:12px;margin-top:22px}
.pvs .card{background:var(--surface);border:1px solid var(--line);border-radius:12px;padding:16px;text-align:left;cursor:pointer}
.pvs .card:hover{border-color:var(--accent);box-shadow:0 2px 10px rgba(37,125,224,.1)}
.pvs .card b{display:block;color:var(--text);margin-bottom:4px}
.pvs .card small{color:var(--muted)}
.pvs .hint{background:var(--surface);border:1px dashed var(--dash);border-radius:12px;padding:28px;text-align:center;color:var(--muted);max-width:620px;margin:30px auto}
.pvs .hint b{color:var(--text)}
.pvs-pop{position:fixed;z-index:2200;background:var(--surface);border:1px solid var(--line);border-radius:10px;box-shadow:0 10px 30px rgba(20,30,50,.16);padding:6px;min-width:210px;max-width:320px;max-height:70vh;overflow:auto}
.pvs-pop .ph{font-weight:700;padding:6px 8px 4px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.pvs-pop .pl{font-size:10.5px;font-weight:700;text-transform:uppercase;letter-spacing:.5px;color:var(--faint);padding:8px 8px 3px}
.pvs-pop .pi{display:flex;align-items:center;gap:8px;width:100%;text-align:left;border:0;background:none;padding:6px 8px;border-radius:6px}
.pvs-pop .pi:hover{background:var(--hover)}
.pvs-pop .pi.on{color:var(--accent);font-weight:600}
.pvs-pop .pi.on::after{content:"✓";margin-left:auto}
.pvs-pop .pi.danger{color:var(--danger)}
.pvs-pop hr{border:0;border-top:1px solid var(--line2);margin:5px 0}
.pvs .fpanel{width:290px;padding:4px}
.pvs .fpanel input[type=search],.pvs .fpanel input[type=number],.pvs .fpanel input[type=date]{width:100%;border:1px solid var(--line);border-radius:7px;padding:6px 8px}
.pvs .fvals{max-height:260px;overflow:auto;border:1px solid var(--line2);border-radius:7px;margin:6px 0;padding:4px}
.pvs .fvals label{display:flex;align-items:center;gap:7px;padding:3px 4px;border-radius:5px;cursor:pointer}
.pvs .fvals label:hover{background:var(--soft)}
.pvs .fvals label span{flex:1;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.pvs .fvals label small{color:var(--faint)}
.pvs .fval{display:flex;align-items:center}
.pvs .fval label{flex:1;min-width:0}
.pvs .fval button{flex:none}
.pvs .frow{display:flex;gap:6px;align-items:center;margin:6px 0}
.pvs .links{display:flex;gap:10px;font-size:12px}
.pvs .links a{color:var(--accent);cursor:pointer}
.pvs-modal{position:fixed;top:0;left:0;right:0;bottom:0;width:100vw;height:100vh;margin:0;box-sizing:border-box;background:rgba(20,28,40,.38);z-index:2000;display:flex;align-items:center;justify-content:center;padding:20px}
.pvs-modal[hidden]{display:none}
.pvs .mbox{background:var(--surface);border-radius:14px;width:min(760px,100%);max-height:90vh;display:flex;flex-direction:column;box-shadow:0 20px 60px rgba(0,0,0,.25)}
.pvs .mbox.wide{width:min(1100px,100%)}
.pvs .mh{display:flex;align-items:center;padding:14px 18px;border-bottom:1px solid var(--line);font-size:15px}
.pvs .mh b{flex:1}
.pvs .x{border:0;background:none;font-size:22px;line-height:1;color:var(--muted);padding:0 4px}
.pvs .mb{padding:16px 18px;overflow:auto}
.pvs .tabs{display:flex;gap:4px;border-bottom:1px solid var(--line);margin:-4px 0 14px}
.pvs .tabs button{border:0;background:none;padding:8px 12px;border-bottom:2px solid transparent;color:var(--muted)}
.pvs .tabs button.on{color:var(--accent);border-bottom-color:var(--accent);font-weight:600}
.pvs .dz{display:block;border:2px dashed var(--dash);border-radius:12px;padding:30px;text-align:center;cursor:pointer;color:var(--muted)}
.pvs .dz:hover{border-color:var(--accent);background:var(--accent-soft)}
.pvs .dz b{display:block;color:var(--text);font-size:14px;margin-bottom:4px}
.pvs .dz input{display:none}
.pvs .fl{display:block;margin:10px 0 4px;font-weight:600;font-size:12px}
.pvs .inp{width:100%;border:1px solid var(--line);border-radius:8px;padding:7px 9px}
.pvs textarea.inp{min-height:150px;font-family:ui-monospace,Consolas,monospace;font-size:12px}
.pvs .msg{margin-top:12px;font-size:12px;min-height:18px}
.pvs .msg.err{color:var(--danger)}
.pvs .msg.ok{color:var(--ok)}
.pvs .small{font-size:12px;color:var(--muted)}
.pvs .sheetlist{display:flex;flex-wrap:wrap;gap:6px;margin-top:10px}
.pvs .replist{border:1px solid var(--line);border-radius:10px;overflow:hidden;margin-top:12px}
.pvs .rep{display:flex;align-items:center;gap:10px;padding:9px 12px;border-bottom:1px solid var(--line2)}
.pvs .rep:last-child{border-bottom:0}
.pvs .rep div{flex:1;min-width:0}
.pvs .rep small{color:var(--muted);display:block}
.pvs-toast{position:absolute;left:50%;bottom:26px;transform:translateX(-50%) translateY(20px);background:var(--tipbg);color:#fff;padding:9px 16px;border-radius:9px;opacity:0;transition:.2s;pointer-events:none;z-index:70;font-size:12.5px;max-width:80vw}
.pvs-toast.on{opacity:1;transform:translateX(-50%)}
.pvs .dropov{position:absolute;inset:12px;border:3px dashed var(--accent);border-radius:18px;background:var(--accent-soft);z-index:80;display:flex;align-items:center;justify-content:center;font-size:20px;font-weight:700;color:var(--accent);pointer-events:none}
.pvs .dropov[hidden]{display:none}
.pvs .busy{position:absolute;inset:0;background:var(--overlay);z-index:90;display:flex;align-items:center;justify-content:center;font-weight:600}
.pvs .busy[hidden]{display:none}
.pvs.pvs-narrow .app{grid-template-columns:1fr;overflow:auto}
.pvs.pvs-narrow aside{border-right:0;border-bottom:1px solid var(--line)}
.pvs.pvs-narrow .flist{max-height:220px}
.pvs.pvs-narrow .zones{max-height:none}
.pvs.pvs-narrow .pv{grid-template-columns:130px minmax(0,1fr)}
.pvs.pvs-narrow main{min-height:560px}

.pvs input,.pvs select,.pvs textarea{background:var(--surface);color:var(--text)}
.pvs input[type=checkbox]{accent-color:var(--accent)}
.pvs header .btn{color:var(--text)}
.pvs .cfi{float:left;margin-right:8px;font-size:11px;line-height:1.6}
.pvs .cfh{opacity:0}
.pvs table.pt td.cfbar{background-repeat:no-repeat}
.pvs .cflist{border:1px solid var(--line);border-radius:10px;overflow:hidden;margin-top:12px}
.pvs .cfrow{display:flex;align-items:center;gap:10px;padding:8px 10px;border-bottom:1px solid var(--line2)}
.pvs .cfrow:last-child{border-bottom:0}
.pvs .cfrow.off{opacity:.5}
.pvs .cfrow .cfd{flex:1;min-width:0}
.pvs .cfrow .cfd b{display:block;font-size:12.5px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.pvs .cfrow .cfd small{color:var(--muted);font-size:11.5px}
.pvs .cfrow .btn{padding:3px 8px;font-size:12px}
.pvs .cfsw{display:flex;border-radius:5px;overflow:hidden;border:1px solid var(--line);flex:none}
.pvs .cfsw span{width:22px;height:20px;display:flex;align-items:center;justify-content:center;font-size:10px;font-variant-numeric:tabular-nums}
.pvs .cfprev{display:flex;flex-wrap:wrap;gap:0;border:1px solid var(--line);border-radius:8px;overflow:hidden;margin-top:6px;background:var(--surface)}
.pvs .cfprev div{flex:1 1 0;min-width:70px;padding:6px 8px;text-align:right;font-size:12px;font-variant-numeric:tabular-nums;border-right:1px solid var(--line2);background-repeat:no-repeat}
.pvs .cfprev div:last-child{border-right:0}
.pvs .cfopts{display:flex;flex-wrap:wrap;gap:6px}
.pvs .cfopts button{border:1px solid var(--line);background:var(--surface);border-radius:8px;padding:5px 8px;font-size:12px;cursor:pointer;display:inline-flex;align-items:center;gap:6px;color:var(--text2)}
.pvs .cfopts button.on{outline:2px solid var(--accent);outline-offset:1px;color:var(--text)}
.pvs .cfopts button i{width:12px;height:14px;display:inline-block}
.pvs .cfnew{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:8px;margin-top:12px}
.pvs .cfnew button{border:1px solid var(--line);background:var(--surface);border-radius:10px;padding:10px;text-align:left;cursor:pointer;color:var(--text)}
.pvs .cfnew button:hover{border-color:var(--accent);background:var(--accent-soft)}
.pvs .cfnew button b{display:block;font-size:12.5px;margin-bottom:3px}
.pvs .cfnew button small{color:var(--muted);font-size:11.5px;line-height:1.35;display:block}
@media (max-width:700px){
.pvs .cfnew{grid-template-columns:1fr 1fr}
}
.pvs .app.pano-mode{grid-template-columns:minmax(0,1fr)}
.pvs .app.pano-mode>aside{display:none}
.pvs .pano{max-width:1600px;margin:0 auto}
.pvs .pbar{display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin-bottom:10px}
.pvs .pbar .inp{width:auto;padding:5px 8px;font-size:13px;font-weight:600}
.pvs .pbar label{display:inline-flex;align-items:center;gap:5px;font-size:12px;color:var(--muted);cursor:pointer}
.pvs .pslc{display:flex;flex-wrap:wrap;gap:6px;align-items:center;margin-bottom:12px;min-height:6px}
.pvs .slc{display:inline-flex;align-items:center;gap:6px;border:1px solid var(--line);background:var(--surface);border-radius:8px;padding:5px 10px;font-size:12.5px;cursor:pointer;color:var(--text);max-width:320px}
.pvs .slc span{overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:var(--muted)}
.pvs .slc:hover{border-color:var(--accent)}
.pvs .slc.on{border-color:var(--accent-line);background:var(--accent-soft);color:var(--accent-ink)}
.pvs .slc.on span{color:var(--accent-ink)}
.pvs .slc.cross{border-style:dashed}
.pvs .pgrid{display:grid;grid-template-columns:repeat(12,minmax(0,1fr));grid-auto-rows:72px;gap:12px;grid-auto-flow:row dense}
.pvs .pw{position:relative;background:var(--surface);border:1px solid var(--line);border-radius:12px;display:flex;flex-direction:column;min-width:0;min-height:0;overflow:hidden}
.pvs .pwh{display:flex;align-items:center;gap:6px;padding:9px 10px 0 14px;min-height:30px;flex:none}
.pvs .pwt{flex:1;min-width:0;font-weight:700;font-size:13.5px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.pvs .pws{font-size:11.5px;color:var(--muted);padding:0 14px;flex:none;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.pvs .pwa{display:flex;gap:1px;opacity:0;transition:opacity .15s;flex:none}
.pvs .pw:hover .pwa,.pvs .pgrid.edit .pwa{opacity:1}
.pvs .pwa button{border:0;background:none;color:var(--muted);padding:4px 5px;border-radius:6px;cursor:pointer;display:inline-flex}
.pvs .pwa button:hover{background:var(--hover);color:var(--accent)}
.pvs .pwa button.del:hover{color:var(--danger);background:var(--danger-soft)}
.pvs .pwb{flex:1;min-height:0;position:relative;overflow:hidden;padding:4px 10px 10px}
.pvs .pwb.scroll{overflow:auto}
.pvs .pwb svg{display:block}
.pvs .pwb table.pt{font-size:12px}
.pvs .pwb table.pt td{cursor:default}
.pvs .pw-text{white-space:pre-wrap;line-height:1.5;color:var(--text2);overflow:auto;height:100%}
.pvs .pw-msg{display:flex;height:100%;align-items:center;justify-content:center;text-align:center;color:var(--faint);font-size:12.5px;padding:10px}
.pvs .pgrid.edit .pw{box-shadow:0 0 0 1px var(--dash)}
.pvs .pgrid.edit .pwh{cursor:grab}
.pvs .pw.dragover{box-shadow:0 0 0 2px var(--accent)!important}
.pvs .pw.dragging{opacity:.45}
.pvs .prs{position:absolute;right:0;bottom:0;width:18px;height:18px;cursor:nwse-resize;display:none;z-index:2}
.pvs .prs::after{content:"";position:absolute;right:4px;bottom:4px;width:8px;height:8px;border-right:2px solid var(--faint);border-bottom:2px solid var(--faint);border-radius:0 0 3px 0}
.pvs .pgrid.edit .prs{display:block}
.pvs .pw.resizing{box-shadow:0 0 0 2px var(--accent)!important}
.pvs .padd{border:2px dashed var(--dash);border-radius:12px;display:flex;align-items:center;justify-content:center;color:var(--muted);cursor:pointer;font-size:13px;background:none;grid-column:span 3;grid-row:span 2}
.pvs .padd:hover{border-color:var(--accent);color:var(--accent);background:var(--accent-soft)}
.pvs .wed{display:grid;grid-template-columns:minmax(0,430px) minmax(0,1fr);gap:18px;align-items:start}
.pvs .wform{max-height:min(66vh,640px);overflow:auto;padding-right:8px}
.pvs .wprev{background:var(--bg);border-radius:12px;padding:14px;position:sticky;top:0;min-height:200px}
.pvs .wprev .pw{margin:0 auto}
.pvs .wsec{border-top:1px solid var(--line2);padding-top:10px;margin-top:12px}
.pvs .wsec h4{margin:0 0 6px;font-size:11px;text-transform:uppercase;letter-spacing:.5px;color:var(--faint);display:flex;align-items:center;gap:6px}
.pvs .wrow{display:grid;grid-template-columns:118px minmax(0,1fr);gap:8px;align-items:center;margin:7px 0}
.pvs .wrow>span{font-size:12.5px;color:var(--muted)}
.pvs .wrow .inp{padding:5px 8px;font-size:12.5px}
.pvs .wrow2{display:flex;gap:6px;align-items:center}
.pvs .wrow2 .inp{flex:1;min-width:0}
.pvs .cbs{display:flex;flex-wrap:wrap;gap:4px 14px;font-size:12.5px}
.pvs .cbs label{display:inline-flex;gap:5px;align-items:center;cursor:pointer}
.pvs .ctypes{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:6px}
.pvs .ctypes button{border:1px solid var(--line);background:var(--surface);border-radius:8px;padding:7px 2px 5px;font-size:11px;display:flex;flex-direction:column;align-items:center;gap:3px;color:var(--text2);cursor:pointer}
.pvs .ctypes button:hover{border-color:var(--accent)}
.pvs .ctypes button.on{border-color:var(--accent);background:var(--accent-soft);color:var(--accent-ink);font-weight:600}
.pvs .wtypes{display:flex;gap:6px;margin-bottom:4px}
.pvs .wtypes button{flex:1;border:1px solid var(--line);background:var(--surface);border-radius:8px;padding:7px 4px;font-size:12.5px;color:var(--text2);cursor:pointer}
.pvs .wtypes button.on{border-color:var(--accent);background:var(--accent-soft);color:var(--accent-ink);font-weight:700}
.pvs .pals{display:flex;flex-wrap:wrap;gap:6px}
.pvs .pals button{border:1px solid var(--line);border-radius:7px;padding:3px;background:var(--surface);display:flex;cursor:pointer}
.pvs .pals button i{width:9px;height:16px;display:block}
.pvs .pals button i:first-child{border-radius:3px 0 0 3px}
.pvs .pals button i:last-child{border-radius:0 3px 3px 0}
.pvs .pals button.on{outline:2px solid var(--accent);outline-offset:1px}
.pvs .wvals .wrow2{margin:4px 0}
.pvs .xbtn{border:0;background:none;color:var(--faint);font-size:16px;line-height:1;padding:2px 6px;border-radius:5px;cursor:pointer}
.pvs .xbtn:hover{color:var(--danger);background:var(--danger-soft)}
.pvs .wflt{border:1px solid var(--line2);border-radius:8px;padding:6px 8px;margin:6px 0}
.pvs .wflt select[multiple]{width:100%;min-height:80px;font-size:12px;border:1px solid var(--line);border-radius:6px}
.pvs .slcpop{width:290px;padding:6px}
.pvs .slcpop .fvals{max-height:260px}
.pvs .slcpop .inp{padding:5px 8px;font-size:12.5px}
.pvs .preset{display:flex;flex-wrap:wrap;gap:4px;margin:6px 0}
.pvs .preset button{border:1px solid var(--line);background:var(--surface);border-radius:999px;padding:2px 9px;font-size:11.5px;cursor:pointer;color:var(--text2)}
.pvs .preset button:hover{border-color:var(--accent);color:var(--accent)}
@media (max-width:900px){
.pvs .wed{grid-template-columns:1fr}
.pvs .wprev{position:static}
}
.pvs .calcbar{display:flex;align-items:center;gap:6px;padding:0 12px 8px}
.pvs .btn.sm{padding:4px 10px;font-size:12px}
.pvs .t-calc{background:rgba(106,76,226,.13);color:var(--calc-fg)}
.pvs .fx{flex:none;font-size:10px;font-weight:700;color:var(--calc-fg);font-style:italic}
.pvs .fsep{font-size:10.5px;font-weight:700;text-transform:uppercase;letter-spacing:.5px;color:var(--faint);padding:10px 6px 4px;display:flex;align-items:center;gap:6px}
.pvs .fld.err .fn{color:var(--danger);text-decoration:underline dotted}
.pvs .cgrid{display:grid;grid-template-columns:minmax(0,1fr) 270px;gap:18px}
.pvs .cside .clist{max-height:190px;overflow:auto;border:1px solid var(--line2);border-radius:8px;padding:4px;margin:4px 0 10px}
.pvs .clist button{display:flex;gap:6px;align-items:center;width:100%;text-align:left;border:0;background:none;padding:4px 6px;border-radius:5px;font-size:12px;color:var(--text)}
.pvs .clist button:hover{background:var(--hover)}
.pvs .clist button small{color:var(--faint);margin-left:auto;white-space:nowrap}
.pvs .clist .fdesc{display:block;color:var(--muted);font-size:11px}
.pvs .radio{display:flex;gap:9px;align-items:flex-start;padding:8px 10px;border:1px solid var(--line);border-radius:8px;margin:6px 0;cursor:pointer;font-size:12.5px;line-height:1.45}
.pvs .radio input{margin-top:3px}
.pvs .radio:has(input:checked){border-color:var(--accent);background:var(--accent-soft)}
.pvs .radio code,.pvs .cmain code{background:var(--hover);border-radius:4px;padding:0 4px;font-size:11.5px}
.pvs .cprev{margin-top:12px;border:1px solid var(--line2);border-radius:8px;padding:10px 12px;font-size:12.5px;background:var(--soft);min-height:46px;overflow:auto}
.pvs .cprev.err{color:var(--danger);border-color:var(--danger)}
.pvs .cprev table{border-collapse:collapse;font-size:12px}
.pvs .cprev th,.pvs .cprev td{padding:3px 10px 3px 0;text-align:left;white-space:nowrap}
.pvs .cprev th{color:var(--muted);font-weight:600}
@media (max-width:760px){
.pvs .cgrid{grid-template-columns:1fr}
}
.pvs .hq{display:inline-flex;align-items:center;justify-content:center;width:16px;height:16px;border-radius:50%;border:1px solid var(--dash);background:var(--surface);color:var(--muted);font-size:10.5px;font-weight:700;line-height:1;padding:0;cursor:help;vertical-align:middle;flex:none;text-transform:none;letter-spacing:0}
.pvs .hq:hover{border-color:var(--accent);color:var(--accent);background:var(--accent-soft)}
.pvs .app.nopanel{grid-template-columns:minmax(0,1fr)}
.pvs .app.nopanel>aside{display:none}
.pvs .btn.on{background:var(--accent-soft);border-color:var(--accent-line);color:var(--accent-ink)}
.pvs .thm{display:flex;align-items:center;gap:10px}
.pvs .thm .sw{display:inline-flex;border-radius:5px;overflow:hidden;border:1px solid var(--line);flex:none}
.pvs .thm .sw i{width:12px;height:18px;display:block}
.pvs-help{position:fixed;top:0;left:0;right:0;bottom:0;width:100vw;height:100vh;margin:0;box-sizing:border-box;z-index:2100;background:rgba(20,28,40,.38);display:flex;align-items:center;justify-content:center;padding:20px}
.pvs-help[hidden]{display:none}
.pvs .hbox{background:var(--surface);color:var(--text);border-radius:14px;width:min(980px,100%);height:min(720px,92vh);display:flex;flex-direction:column;box-shadow:0 20px 60px rgba(0,0,0,.3)}
.pvs .hbox .mh{gap:12px}
.pvs .hbox .mh input{flex:0 1 260px;border:1px solid var(--line);border-radius:8px;padding:6px 9px;font-size:12.5px}
.pvs .hwrap{flex:1;min-height:0;display:grid;grid-template-columns:230px minmax(0,1fr)}
.pvs .hnav{overflow:auto;border-right:1px solid var(--line);padding:10px 8px;background:var(--soft)}
.pvs .hnav a{display:block;padding:6px 10px;border-radius:7px;color:var(--text2);cursor:pointer;font-size:12.5px}
.pvs .hnav a:hover{background:var(--hover)}
.pvs .hnav a.on{background:var(--accent-soft);color:var(--accent-ink);font-weight:600}
.pvs .hbody{position:relative;overflow:auto;padding:6px 26px 40px;font-size:13.5px;line-height:1.6}
.pvs .hbody section{padding:14px 14px 6px;margin:0 -14px 8px;border-radius:10px;transition:background .3s}
.pvs .hbody section.hl{background:var(--accent-soft)}
.pvs .hbody section[hidden]{display:none}
.pvs .hbody h3{font-size:16px;margin:4px 0 8px}
.pvs .hbody p{margin:0 0 9px}
.pvs .hbody ul{margin:0 0 10px;padding-left:20px}
.pvs .hbody li{margin:3px 0}
.pvs .hbody b{color:var(--text)}
.pvs .hbody a{color:var(--accent);cursor:pointer}
.pvs .hbody kbd{border:1px solid var(--dash);border-bottom-width:2px;border-radius:4px;padding:0 5px;font-size:11.5px;background:var(--soft)}
.pvs .hbody code{background:var(--hover);border-radius:4px;padding:0 4px;font-size:12px}
@media (max-width:700px){
.pvs .hwrap{grid-template-columns:1fr}
.pvs .hnav{display:none}
}
.pvs .mbox.sm{width:min(600px,100%)}
.pvs .mbox{margin:auto}
.pvs .fdlg textarea.inp{min-height:130px}
.pvs .fdlg .tabs{margin-top:-6px}
.pvs .fdlg .fvals{max-height:300px}
.pvs .fdlg .inp{font-size:13px}
.pvs .finfo{margin-top:10px;padding:8px 10px;border-radius:8px;background:var(--soft);border:1px solid var(--line2);font-size:12.5px;min-height:20px}
.pvs .finfo .miss{color:var(--danger)}
.pvs .vtag{font-size:10.5px;color:var(--faint);margin-left:6px;font-weight:400}
.pvs .rep .btn{padding:4px 9px;font-size:12px}
.pvs-nosample [data-open=sample],.pvs-nosample [data-t=sample]{display:none}
.pvs-nohelp .hq,.pvs-nohelp [data-help]{display:none!important}

.pvs.pvs-layer{position:static!important;display:block!important;width:0!important;height:0!important;min-height:0!important;overflow:visible!important;background:none!important;margin:0!important;padding:0!important;border:0!important;transform:none!important;filter:none!important}
`;
const TEMPLATE=`
<header>
  <div class="brand">
    <svg width="22" height="22" viewBox="0 0 24 24" aria-hidden="true"><rect x="2" y="2" width="20" height="20" rx="5" fill="#257de0"/><rect x="6" y="12" width="3" height="6" rx="1" fill="#fff"/><rect x="10.5" y="8" width="3" height="10" rx="1" fill="#fff"/><rect x="15" y="5" width="3" height="13" rx="1" fill="#fff"/></svg>
    Pivot Stüdyo
  </div>
  <div data-id="dsInfo" class="ds">Veri yüklenmedi</div>
  <div class="sp"></div>
  <button data-id="bSrc" class="btn pri">＋ Veri Kaynağı</button>
  <button data-id="bRep" class="btn" title="Düzeni (veri olmadan) kaydedin ve geri getirin">Görünümler ▾</button>
  <button data-id="bExp" class="btn">Dışa Aktar ▾</button>
  <button data-id="bTheme" class="btn" title="Tema seçin">Tema ▾</button>
  <button data-id="bHelp" class="btn" title="Yardım menüsü"><span class="hq" style="pointer-events:none">?</span> Yardım</button>
</header>

<div class="app">
  <aside>
    <div class="sec-h">Alanlar <button class="hq" data-help="alanlar" title="Yardım: Alanlar">?</button> <input data-id="fSearch" type="search" placeholder="Alan ara…"></div>
    <div class="calcbar"><button data-id="bCalc" class="btn sm" title="Diğer alanlardan formülle yeni bir alan oluşturun">＋ Hesaplanan Alan</button><button class="hq" data-help="hesaplanan" title="Yardım: Hesaplanan alanlar">?</button></div>
    <div data-id="fieldList" class="flist"></div>
    <div class="zones">
      <div class="zone" data-z="vals"><div class="zh"><i style="background:var(--z-vals)"></i>Değerler <button class="hq" data-help="degerler" title="Yardım: Değerler">?</button></div><div class="chips"></div></div>
    </div>
  </aside>
  <main>
    <div class="toolbar">
      <button data-id="bPanel" class="btn on" title="Alanlar ve Değerler panelini gizle / göster"><svg width="15" height="15" viewBox="0 0 16 16" aria-hidden="true"><rect x="1.5" y="2.5" width="13" height="11" rx="2" fill="none" stroke="currentColor" stroke-width="1.4"/><rect x="2.2" y="3.2" width="4.3" height="9.6" rx="1" fill="currentColor"/></svg> Panel</button>
      <div class="seg" data-id="views"><button data-v="table">Tablo</button><button data-v="chart">Grafik</button><button data-v="pano">Pano</button><button data-v="raw">Ham Veri</button></div>
      <div class="opts" data-id="tblOpts">
        <label><input type="checkbox" data-o="tot"> Toplamlar</label>
        <label><input type="checkbox" data-o="sub"> Ara toplamlar</label>
        <label><input type="checkbox" data-o="heat"> Isı haritası</label>
        <label>Ondalık <select data-o="dec"><option value="0">0</option><option value="1">1</option><option value="2">2</option><option value="3">3</option></select></label>
        <button class="btn sm" data-id="bCF" title="Renk ölçekleri, veri çubukları, simge kümeleri ve hücre kuralları">Koşullu biçimlendirme…</button>
        <button class="hq" data-help="tablo" title="Yardım: Tablo seçenekleri">?</button>
      </div>
      <div class="opts" data-id="chOpts">
        <label>Grafik <select data-o="chart">
          <option value="bar">Sütun (gruplu)</option><option value="stack">Sütun (yığılmış)</option><option value="stack100">Sütun (%100 yığılmış)</option>
          <option value="hbar">Çubuk (yatay)</option><option value="line">Çizgi</option><option value="area">Alan</option>
          <option value="barline">Sütun + çizgi</option><option value="pie">Pasta</option><option value="donut">Halka</option><option value="treemap">Ağaç haritası</option><option value="heatmap">Isı haritası</option></select></label>
        <label><input type="checkbox" data-o="lbl"> Değer etiketleri</label>
        <button class="btn sm" data-id="bDesign" title="Başlık, renkler, eksenler, hedef çizgisi ve sayı biçimi">Tasarım…</button>
        <label>En fazla <select data-o="max"><option>10</option><option>20</option><option>30</option><option>50</option><option>100</option></select> kategori</label>
        <button class="hq" data-help="grafik" title="Yardım: Grafikler">?</button>
      </div>
      <div class="sp"></div>
      <button data-id="bPin" class="btn sm" title="Bu tabloyu veya grafiği bir panoya ekle">＋ Panoya ekle</button>
      <button data-id="bClear" class="btn ghost" title="Tüm alanları ve filtreleri kaldır">Temizle</button>
    </div>
    <div data-id="fbar" class="fbar" hidden></div>
    <div class="pv" data-id="pv">
      <div class="pv-corner"><button data-id="bSwap" class="btn ghost" title="Satır ve sütun alanlarını yer değiştir">⇄ Satır ↔ Sütun</button></div>
      <div class="zone hz" data-z="cols"><div class="zh"><i style="background:var(--z-cols)"></i>Sütunlar <button class="hq" data-help="duzen" title="Yardım: Satırlar ve sütunlar">?</button></div><div class="chips"></div></div>
      <div class="zone vt" data-z="rows"><div class="zh"><i style="background:var(--z-rows)"></i>Satırlar <button class="hq" data-help="duzen" title="Yardım: Satırlar ve sütunlar">?</button></div><div class="chips"></div></div>
      <div data-id="out" class="out"></div>
    </div>
    <div data-id="status" class="status"></div>
  </main>
</div>

<div data-id="pop" class="pvs-pop" hidden></div>
<div data-id="modal" class="pvs-modal" hidden><div class="mbox" data-id="mbox"><div class="mh"><b data-id="mTitle"></b><button class="x" data-close aria-label="Kapat">×</button></div><div data-id="mBody" class="mb"></div></div></div>
<div data-id="tip" class="pvs-tip" hidden></div>
<div data-id="help" class="pvs-help" hidden><div class="hbox"><div class="mh"><b>Yardım</b><input data-id="hSearch" type="search" placeholder="Yardımda ara…"><button class="x" data-hclose aria-label="Kapat">×</button></div><div class="hwrap"><nav data-id="hNav" class="hnav"></nav><div data-id="hBody" class="hbody"></div></div></div></div>
<div data-id="toast" class="pvs-toast"></div>
<div data-id="dropOv" class="dropov" hidden>Dosyayı bırakın — Excel, CSV veya JSON</div>
<div data-id="busy" class="busy" hidden>Yükleniyor…</div>

`;
function injectCSS(){
  if(document.querySelector('style[data-pivot-studyo]'))return;
  const st=document.createElement('style');st.setAttribute('data-pivot-studyo',VERSION);st.textContent=CSS;document.head.appendChild(st);
}
function create(target,OPT){
OPT=OPT||{};
const host=typeof target==='string'?document.querySelector(target):target;
if(!host)throw new Error('PivotStudyo: hedef öğe bulunamadı.');
injectCSS();
const ROOT=document.createElement('div');ROOT.className='pvs';ROOT.innerHTML=TEMPLATE;
ROOT.style.height=OPT.height!=null?(typeof OPT.height==='number'?OPT.height+'px':OPT.height):(host.clientHeight>200?'100%':'680px');
host.appendChild(ROOT);
// Açılan pencereler (menü, pencere, yardım, ipucu) sayfa gövdesine taşınır; böylece
// bileşenin kapsayıcılarındaki transform / filter / overflow / contain gibi özelliklerden etkilenmez.
const LAYER=document.createElement('div');LAYER.className='pvs pvs-layer';LAYER.setAttribute('data-pivot-studyo-layer','');
(typeof OPT.overlayContainer==='string'?document.querySelector(OPT.overlayContainer):OPT.overlayContainer||document.body).appendChild(LAYER);
['pop','modal','tip','help'].forEach(id=>{const el=ROOT.querySelector('[data-id='+id+']');if(el)LAYER.appendChild(el);});
const KEY=OPT.storageKey||'pivotStudyo';
const FT=OPT.fieldTypes||{};
const HANDLERS={},LISTENERS=[];
const listen=(t,e,f)=>{t.addEventListener(e,f);LISTENERS.push([t,e,f]);};

/* ============================== Sabitler ============================== */
const PAL=['#257de0','#f47230','#00b894','#f2a600','#ee7fac','#008a17','#6a4ce2','#ec4647'];
const BLANK='∅', TOTAL='\u0002', SEP='\u001f', COUNT_F='__count';
const MONTHS=['Ocak','Şubat','Mart','Nisan','Mayıs','Haziran','Temmuz','Ağustos','Eylül','Ekim','Kasım','Aralık'];
const MON3=['Oca','Şub','Mar','Nis','May','Haz','Tem','Ağu','Eyl','Eki','Kas','Ara'];
const DAYS=['Pazartesi','Salı','Çarşamba','Perşembe','Cuma','Cumartesi','Pazar'];
const AGG={sum:'Toplam',count:'Adet',avg:'Ortalama',min:'En Küçük',max:'En Büyük',distinct:'Farklı Adet',calc:'Formül'};
const AGG_BY_TYPE={number:['sum','count','avg','min','max','distinct'],date:['count','distinct','min','max'],text:['count','distinct'],count:['count'],calc:['calc']};
const SHOW={v:'Değer',pg:'% Genel Toplam',pr:'% Satır Toplamı',pc:'% Sütun Toplamı',rr:'Birikimli toplam (satırlar)',rc:'Birikimli toplam (sütunlar)'};
const isPct=v=>v.show==='pg'||v.show==='pr'||v.show==='pc';
const GRP={y:'Yıl',q:'Yıl-Çeyrek',ym:'Yıl-Ay',m:'Ay',d:'Gün',wd:'Haftanın Günü'};
const SORT={asc:'A → Z (artan)',desc:'Z → A (azalan)',vdesc:'Değere göre (büyükten küçüğe)',vasc:'Değere göre (küçükten büyüğe)'};
const TYPE_LBL={number:'Sayı',text:'Metin',date:'Tarih'};
const TYPE_TAG={number:'123',text:'Abc',date:'Tar',count:'#',calc:'ƒx'};
const ZONE_LBL={rows:'Satırlar',cols:'Sütunlar',vals:'Değerler',filt:'Filtreler'};
const FUNNEL='<svg width="13" height="13" viewBox="0 0 16 16" aria-hidden="true"><path d="M2 3h12l-4.6 5.6V13l-2.8 1.2V8.6z" fill="currentColor"/></svg>';
const LS_REPS=KEY+'.raporlar.v1';
const PAL_DARK=['#338ced','#e76624','#00a888','#d28e05','#e24d8b','#0aac23','#9887ef','#eb6263'];
const THEMES={
  acik:{ad:'Açık',scheme:'light',vars:{},chart:{bg:'#ffffff',text:'#1d2430',label:'#394250',axis:'#5b6575',faint:'#8a93a3',grid:'#e9edf2',zero:'#b8c0cc',other:'#9aa3af',heat:'37,125,224',pal:PAL}},
  koyu:{ad:'Koyu',scheme:'dark',vars:{bg:'#12161d',surface:'#1a2029',soft:'#1f2630',hover:'#283140',line:'#2d3644',line2:'#242b36',dash:'#3c4757',
    text:'#e6eaf0',text2:'#c9d1dc',muted:'#9aa5b4',faint:'#737f90','accent':'#3d93ef','accent-h':'#2b82de','accent-soft':'#1c2d45','accent-ink':'#93c4f8','accent-line':'#2c4769',
    danger:'#f0626a','danger-soft':'#3a2327',neg:'#ff8a7d',ok:'#3ccfa9',gt:'#1e2a3a',gt2:'#243349','tdate-bg':'#3b2b1f','tdate-fg':'#f3a46f','tcount-bg':'#173229',
    tipbg:'#323d4d',overlay:'rgba(18,22,29,.6)','head-bg':'#1a2029','head-text':'#e6eaf0','head-muted':'#9aa5b4','calc-fg':'#a796f2','z-filt':'#737f90','z-cols':'#e76624','z-rows':'#00a888','z-vals':'#338ced'},
    chart:{bg:'#1a2029',text:'#e6eaf0',label:'#c9d1dc',axis:'#9aa5b4',faint:'#737f90',grid:'#2a323e',zero:'#4b5668',other:'#6b7685',heat:'51,140,237',pal:PAL_DARK}},
  lacivert:{ad:'Lacivert (kurumsal)',scheme:'light',vars:{bg:'#edf0f5',soft:'#f5f7fb',hover:'#e9eef6',line:'#dbe1eb',dash:'#c3ccda',text:'#14213a',text2:'#2c3a55',muted:'#56637a',
    accent:'#1f4e8c','accent-h':'#183f72','accent-soft':'#e5ecf6','accent-ink':'#173b6c','accent-line':'#c2d1e6',gt:'#e5ecf6',gt2:'#d9e3f1',
    'head-bg':'#12284a','head-text':'#ffffff','head-muted':'#b9c6da','z-vals':'#1f4e8c'},
    chart:{bg:'#ffffff',text:'#14213a',label:'#2c3a55',axis:'#56637a',faint:'#8a93a3',grid:'#e6eaf1',zero:'#b3bccb',other:'#9aa3af',heat:'31,78,140',pal:PAL}},
  kum:{ad:'Kum (sıcak)',scheme:'light',vars:{bg:'#f4efe6',surface:'#fffdf9',soft:'#faf6ef',hover:'#f1eadf',line:'#e5dccd',line2:'#eee7dc',dash:'#d5c9b4',
    text:'#2b2620',text2:'#463e34',muted:'#6d6152',faint:'#9a8d7a',accent:'#0f766e','accent-h':'#0b5f59','accent-soft':'#e1f0ed','accent-ink':'#0b5c56','accent-line':'#bcdcd7',
    gt:'#f1ebe0',gt2:'#e9e0d1',tipbg:'#2b2620','head-bg':'#fffdf9','head-text':'#2b2620','head-muted':'#6d6152','z-vals':'#0f766e'},
    chart:{bg:'#fffdf9',text:'#2b2620',label:'#463e34',axis:'#6d6152',faint:'#9a8d7a',grid:'#ece4d6',zero:'#c9bca6',other:'#a99d8b',heat:'15,118,110',pal:PAL}}
};
let THEME='acik';
const CH=()=>THEMES[THEME].chart;
function themeTargets(){return typeof LAYER!=='undefined'&&LAYER?[ROOT,LAYER]:[ROOT];}
function applyTheme(name,save){
  if(!THEMES[name])name='acik';THEME=name;const base=THEMES.acik.vars,t=THEMES[name];
  const all=new Set([...Object.keys(THEMES.koyu.vars),...Object.keys(THEMES.lacivert.vars),...Object.keys(THEMES.kum.vars)]);
  for(const el of themeTargets()){all.forEach(k=>el.style.removeProperty('--'+k));
    for(const k in t.vars)el.style.setProperty('--'+k,t.vars[k]);
    el.style.colorScheme=t.scheme;el.setAttribute('data-pvs-theme',name);}
  if(save!==false){try{localStorage.setItem(KEY+'.tema',name);}catch(e){}}
  if(typeof S!=='undefined'&&S.data&&S.data.length)renderMain();
  if(typeof emit==='function')emit('theme',name);
}
function initTheme(){let t=null;try{t=localStorage.getItem(KEY+'.tema');}catch(e){}applyTheme(t||'acik',false);}
function themeMenu(anchor){
  const h=`<div class="pl" style="display:flex;align-items:center;gap:6px">Tema <button class="hq" data-help="gorunum" title="Yardım: Temalar">?</button></div>`+Object.keys(THEMES).map(k=>{const t=THEMES[k],v={...{bg:'#f4f6f9',surface:'#fff',accent:'#257de0','head-bg':'#fff'},...t.vars};
    return `<button class="pi thm${k===THEME?' on':''}" data-act="${k}"><span class="sw"><i style="background:${v['head-bg']}"></i><i style="background:${v.bg}"></i><i style="background:${v.accent}"></i></span>${esc(t.ad)}</button>`;}).join('');
  openPop(anchor,h,act=>{closePop();applyTheme(act);});
}
let PANEL=true;
function setPanel(on){PANEL=!!on;$('.app').classList.toggle('nopanel',!PANEL);const b=$('[data-id=bPanel]');if(b){b.classList.toggle('on',PANEL);b.title=PANEL?'Alanlar ve Değerler panelini gizle':'Alanlar ve Değerler panelini göster';}
  if(S.view==='chart'&&S.data.length)renderMain();}

const S={name:'',curView:null,design:{},cf:[],calc:[],baseW:0,fields:[],raw:[],data:[],rows:[],cols:[],vals:[],filt:[],filters:{},
  view:'table',chart:'bar',opts:{tot:true,sub:true,heat:false,dec:2,lbl:false,max:30},
  collapsed:new Set(),hidden:new Set()};
let LASTP=null, drag=null;

const $=(s,r)=>r?r.querySelector(s):(ROOT.querySelector(s)||LAYER.querySelector(s));
const $$=(s,r)=>r?[...r.querySelectorAll(s)]:[...ROOT.querySelectorAll(s),...LAYER.querySelectorAll(s)];
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const pad=n=>String(n).padStart(2,'0');
const coll=new Intl.Collator('tr',{numeric:true,sensitivity:'base'});
const trunc=(s,n)=>s.length>n?s.slice(0,n-1)+'…':s;
const fmtCache={};
function nf(min,max){const k=min+'_'+max;return fmtCache[k]||(fmtCache[k]=new Intl.NumberFormat('tr-TR',{minimumFractionDigits:min,maximumFractionDigits:max}));}
const pctF=new Intl.NumberFormat('tr-TR',{style:'percent',minimumFractionDigits:1,maximumFractionDigits:1});
const pct0=new Intl.NumberFormat('tr-TR',{style:'percent',maximumFractionDigits:0});
const cmpF=new Intl.NumberFormat('tr-TR',{notation:'compact',maximumFractionDigits:1});
const fmtInt=n=>nf(0,0).format(n);
function fmtDate(ms,withTime){const d=new Date(ms);let s=pad(d.getUTCDate())+'.'+pad(d.getUTCMonth()+1)+'.'+d.getUTCFullYear();
  if(withTime!==false&&(d.getUTCHours()||d.getUTCMinutes()))s+=' '+pad(d.getUTCHours())+':'+pad(d.getUTCMinutes());return s;}
function fmtCell(v,type){if(v==null)return '';if(type==='number')return nf(0,4).format(v);if(type==='date')return fmtDate(v);return String(v);}
function toast(m,ms=2800){const t=$('[data-id=toast]');t.textContent=m;t.classList.add('on');clearTimeout(t._t);t._t=setTimeout(()=>t.classList.remove('on'),ms);}
function busy(on){$('[data-id=busy]').hidden=!on;}
let DLNS=null;const DLREADY=(window.claude&&typeof window.claude.use==='function')?Promise.resolve(window.claude.use('downloads')).then(n=>(DLNS=n)).catch(()=>null):null;
async function dl(blob,name){
  if(DLREADY){const ns=DLNS||await DLREADY;if(ns){try{await ns.save({filename:name,data:blob});}catch(e){if(!e||e.code!=='declined')toast('Dosya kaydedilemedi: '+((e&&(e.message||e.code))||'bilinmeyen hata'),4000);}return;}}
  const a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download=name;document.body.appendChild(a);a.click();setTimeout(()=>{URL.revokeObjectURL(a.href);a.remove();},500);}
const safeName=s=>(s||'rapor').replace(/[\\/:*?"<>|]+/g,'_').slice(0,80);


/* ============================== Formül motoru (eval kullanmaz) ============================== */
const TRMAP={'Ç':'C','Ğ':'G','İ':'I','Ö':'O','Ş':'S','Ü':'U'};
const fkey=n=>n.toLocaleUpperCase('tr').replace(/[ÇĞİÖŞÜ]/g,c=>TRMAP[c]);
const fnum=v=>{if(v==null)return null;if(typeof v==='number')return isFinite(v)?v:null;if(typeof v==='boolean')return v?1:0;return parseNum(String(v));};
const fstr=v=>v==null?'':typeof v==='boolean'?(v?'DOĞRU':'YANLIŞ'):String(v);
const ftrue=v=>v===true||(typeof v==='number'&&v!==0)||(typeof v==='string'&&v!==''&&v!=='0'&&fkey(v)!=='YANLIS'&&fkey(v)!=='FALSE');
const fdate=v=>v==null?null:typeof v==='number'?v:parseDate(String(v));
const fD=v=>{const t=fdate(v);return t==null?null:new Date(t);};
const FN={};
const FDOC=[];
function defn(names,min,max,f,sig,desc){for(const n of names)FN[fkey(n)]={min,max,f,name:names[0]};if(sig)FDOC.push({name:names[0],sig,desc,en:names.slice(1).join(', ')});}
const n1=f=>x=>{x=fnum(x);return x==null?null:f(x);};
defn(['EĞER','IF'],2,3,(c,a,b)=>ftrue(c)?a:(b===undefined?null:b),'EĞER(koşul; doğruysa; yanlışsa)','Koşula göre iki değerden birini verir');
defn(['VE','AND'],1,99,(...a)=>a.every(ftrue),'VE(koşul1; koşul2; …)','Tüm koşullar doğruysa DOĞRU');
defn(['YADA','OR'],1,99,(...a)=>a.some(ftrue),'YADA(koşul1; koşul2; …)','Koşullardan biri doğruysa DOĞRU');
defn(['DEĞİL','NOT'],1,1,a=>!ftrue(a),'DEĞİL(koşul)','Koşulun tersini verir');
defn(['BOŞSA','EĞERBOŞSA','IFNULL','COALESCE'],2,99,(...a)=>{for(const x of a)if(x!=null&&x!=='')return x;return null;},'BOŞSA(değer; yedek)','Değer boşsa yedeği kullanır');
defn(['BÖL','DIVIDE'],2,3,(a,b,alt)=>{a=fnum(a);b=fnum(b);if(a==null||b==null||b===0)return alt===undefined?null:alt;return a/b;},'BÖL(pay; payda; sıfırsa)','Sıfıra bölmede hata yerine alternatif verir');
defn(['YUVARLA','ROUND'],1,2,(x,n)=>{x=fnum(x);if(x==null)return null;const p=10**(fnum(n)||0);return Math.round(x*p)/p;},'YUVARLA(sayı; basamak)','Belirtilen ondalığa yuvarlar');
defn(['YUKARIYUVARLA','CEILING'],1,1,n1(Math.ceil),'YUKARIYUVARLA(sayı)','Yukarı tam sayıya yuvarlar');
defn(['AŞAĞIYUVARLA','FLOOR'],1,1,n1(Math.floor),'AŞAĞIYUVARLA(sayı)','Aşağı tam sayıya yuvarlar');
defn(['MUTLAK','ABS'],1,1,n1(Math.abs),'MUTLAK(sayı)','Mutlak değer');
defn(['KAREKÖK','SQRT'],1,1,n1(x=>x<0?null:Math.sqrt(x)),'KAREKÖK(sayı)','Karekök');
defn(['MİN','MIN'],1,99,(...a)=>{const v=a.map(fnum).filter(x=>x!=null);return v.length?Math.min(...v):null;},'MİN(a; b; …)','En küçük değer');
defn(['MAKS','MAX'],1,99,(...a)=>{const v=a.map(fnum).filter(x=>x!=null);return v.length?Math.max(...v):null;},'MAKS(a; b; …)','En büyük değer');
defn(['YIL','YEAR'],1,1,d=>{d=fD(d);return d?d.getUTCFullYear():null;},'YIL(tarih)','Tarihin yılı');
defn(['AY','MONTH'],1,1,d=>{d=fD(d);return d?d.getUTCMonth()+1:null;},'AY(tarih)','Ay numarası (1–12)');
defn(['GÜN','DAY'],1,1,d=>{d=fD(d);return d?d.getUTCDate():null;},'GÜN(tarih)','Ayın günü');
defn(['ÇEYREK','QUARTER'],1,1,d=>{d=fD(d);return d?Math.floor(d.getUTCMonth()/3)+1:null;},'ÇEYREK(tarih)','Çeyrek (1–4)');
defn(['HAFTANINGÜNÜ','WEEKDAY'],1,1,d=>{d=fD(d);return d?(d.getUTCDay()+6)%7+1:null;},'HAFTANINGÜNÜ(tarih)','1 = Pazartesi … 7 = Pazar');
defn(['TARİH','DATE'],3,3,(y,m,d)=>{y=fnum(y);m=fnum(m);d=fnum(d);return y==null||m==null||d==null?null:Date.UTC(y,m-1,d);},'TARİH(yıl; ay; gün)','Tarih oluşturur');
defn(['BUGÜN','TODAY'],0,0,()=>{const n=new Date();return Date.UTC(n.getFullYear(),n.getMonth(),n.getDate());},'BUGÜN()','Bugünün tarihi');
defn(['GÜNFARK','DAYS','DATEDIFF'],2,2,(a,b)=>{a=fdate(a);b=fdate(b);return a==null||b==null?null:Math.round((b-a)/864e5);},'GÜNFARK(başlangıç; bitiş)','İki tarih arasındaki gün sayısı');
defn(['GÜNEKLE','ADDDAYS'],2,2,(d,n)=>{d=fdate(d);n=fnum(n);return d==null||n==null?null:d+Math.round(n)*864e5;},'GÜNEKLE(tarih; gün)','Tarihe gün ekler (sonuç türünü Tarih seçin)');
defn(['BİRLEŞTİR','CONCAT'],1,99,(...a)=>a.map(fstr).join(''),'BİRLEŞTİR(a; b; …)','Metinleri birleştirir (& ile de yapılabilir)');
defn(['SOLDAN','LEFT'],1,2,(t,n)=>t==null?null:fstr(t).slice(0,n===undefined?1:Math.max(0,fnum(n)||0)),'SOLDAN(metin; adet)','Baştan karakter alır');
defn(['SAĞDAN','RIGHT'],1,2,(t,n)=>{if(t==null)return null;const k=n===undefined?1:fnum(n)||0;return k<=0?'':fstr(t).slice(-k);},'SAĞDAN(metin; adet)','Sondan karakter alır');
defn(['PARÇAAL','MID'],3,3,(t,a,n)=>t==null?null:fstr(t).substr(Math.max(0,(fnum(a)||1)-1),Math.max(0,fnum(n)||0)),'PARÇAAL(metin; başlangıç; adet)','Ortadan karakter alır');
defn(['UZUNLUK','LEN'],1,1,t=>t==null?0:fstr(t).length,'UZUNLUK(metin)','Karakter sayısı');
defn(['BÜYÜKHARF','UPPER'],1,1,t=>t==null?null:fstr(t).toLocaleUpperCase('tr'),'BÜYÜKHARF(metin)','Büyük harfe çevirir');
defn(['KÜÇÜKHARF','LOWER'],1,1,t=>t==null?null:fstr(t).toLocaleLowerCase('tr'),'KÜÇÜKHARF(metin)','Küçük harfe çevirir');
defn(['KIRP','TRIM'],1,1,t=>t==null?null:fstr(t).trim(),'KIRP(metin)','Baştaki ve sondaki boşlukları siler');
defn(['İÇERİR','CONTAINS'],2,2,(t,x)=>t==null?false:fstr(t).toLocaleLowerCase('tr').includes(fstr(x).toLocaleLowerCase('tr')),'İÇERİR(metin; aranan)','Metin aranan ifadeyi içeriyorsa DOĞRU');
defn(['METİN','TEXT'],1,1,t=>t==null?null:fstr(t),'METİN(değer)','Değeri metne çevirir');
defn(['SAYI','VALUE','NUMBER'],1,1,fnum,'SAYI(değer)','Metni sayıya çevirir');
function ferr(m,p){return new Error(m+(p!=null?` (${p+1}. karakter)`:''));}
function tokenize(src){
  const t=[];let i=0;const n=src.length;
  while(i<n){const c=src[i];
    if(/\s/.test(c)){i++;continue;}
    if(c==='['){const j=src.indexOf(']',i);if(j<0)throw ferr('Kapanmamış [ — alan adını ] ile kapatın',i);t.push({k:'f',v:src.slice(i+1,j).trim(),p:i});i=j+1;continue;}
    if(c==='"'||c==="'"){const j=src.indexOf(c,i+1);if(j<0)throw ferr('Kapanmamış metin — tırnağı kapatın',i);t.push({k:'s',v:src.slice(i+1,j),p:i});i=j+1;continue;}
    let m;const rest=src.slice(i);
    if(/\d/.test(c)){m=(src.includes(';')&&/^\d+,\d+/.exec(rest))||/^\d+(?:\.\d+)?/.exec(rest);
      t.push({k:'n',v:+m[0].replace(',','.'),p:i});i+=m[0].length;continue;}
    if((m=/^[A-Za-zÇĞİıÖŞÜçğöşü_][A-Za-z0-9ÇĞİıÖŞÜçğöşü_]*/.exec(rest))){t.push({k:'i',v:m[0],p:i});i+=m[0].length;continue;}
    if((m=/^(<>|<=|>=|!=|==|[-+*\/%^&=<>(),;])/.exec(rest))){t.push({k:'o',v:m[0],p:i});i+=m[0].length;continue;}
    throw ferr('Beklenmeyen karakter "'+c+'"',i);
  }
  return t;
}
function compileFormula(src,ref){
  const T=tokenize(String(src||''));let p=0;
  if(!T.length)throw ferr('Formül boş');
  const peek=()=>T[p],isOp=v=>T[p]&&T[p].k==='o'&&T[p].v===v;
  const expect=v=>{if(!isOp(v))throw ferr(`"${v}" bekleniyordu`,T[p]?T[p].p:src.length);p++;};
  const arith=(op,a,b)=>c=>{const x=fnum(a(c)),y=fnum(b(c));if(x==null||y==null)return null;
    switch(op){case '+':return x+y;case '-':return x-y;case '*':return x*y;case '/':return y===0?null:x/y;case '%':return y===0?null:x%y;case '^':return x**y;}};
  const cmp=(op,a,b)=>c=>{const x=a(c),y=b(c);let r;
    if(x==null||y==null||x===''||y===''){const ex=x==null||x==='',ey=y==null||y==='';r=ex&&ey?0:(ex?-1:1);if(op!=='='&&op!=='=='&&op!=='<>'&&op!=='!=')return false;}
    else if(typeof x==='number'&&typeof y==='number')r=x-y;
    else if(typeof x==='boolean'||typeof y==='boolean')r=(ftrue(x)?1:0)-(ftrue(y)?1:0);
    else{const nx=fnum(x),ny=fnum(y);r=(typeof x==='number'||typeof y==='number')&&nx!=null&&ny!=null?nx-ny:coll.compare(fstr(x),fstr(y));}
    switch(op){case '=':case '==':return r===0;case '<>':case '!=':return r!==0;case '<':return r<0;case '>':return r>0;case '<=':return r<=0;case '>=':return r>=0;}};
  function eq(){let a=cat();while(T[p]&&T[p].k==='o'&&['=','==','<>','!=','<','>','<=','>='].includes(T[p].v)){const op=T[p++].v;a=cmp(op,a,cat());}return a;}
  function cat(){let a=add();while(isOp('&')){p++;const l=a,r=add();a=c=>fstr(l(c))+fstr(r(c));}return a;}
  function add(){let a=mul();while(isOp('+')||isOp('-')){const op=T[p++].v;a=arith(op,a,mul());}return a;}
  function mul(){let a=un();while(isOp('*')||isOp('/')||isOp('%')){const op=T[p++].v;a=arith(op,a,un());}return a;}
  function un(){if(isOp('-')){p++;const a=un();return c=>{const x=fnum(a(c));return x==null?null:-x;};}if(isOp('+')){p++;return un();}return pw();}
  function pw(){const a=prim();if(isOp('^')){p++;return arith('^',a,un());}return a;}
  function prim(){
    const t=peek();if(!t)throw ferr('Formül eksik bitiyor',src.length);
    if(t.k==='n'){p++;const v=t.v;return()=>v;}
    if(t.k==='s'){p++;const v=t.v;return()=>v;}
    if(t.k==='f'){p++;if(!t.v)throw ferr('Boş alan adı []',t.p);return ref(t.v,t.p);}
    if(t.k==='o'&&t.v==='('){p++;const e=eq();expect(')');return e;}
    if(t.k==='i'){p++;const K=fkey(t.v);
      if(isOp('(')){const f=FN[K];if(!f)throw ferr(`Bilinmeyen fonksiyon: ${t.v}`,t.p);p++;const args=[];
        if(!isOp(')')){args.push(eq());while(isOp(';')||isOp(',')){p++;args.push(eq());}}
        expect(')');
        if(args.length<f.min||args.length>f.max)throw ferr(`${f.name} ${f.min===f.max?f.min:f.min+'–'+(f.max>9?'…':f.max)} bağımsız değişken alır, ${args.length} verildi`,t.p);
        const fn=f.f;return c=>fn(...args.map(a=>a(c)));}
      if(K==='DOGRU'||K==='TRUE')return()=>true;
      if(K==='YANLIS'||K==='FALSE')return()=>false;
      if(K==='BOS'||K==='NULL')return()=>null;
      throw ferr(`"${t.v}" tanınmadı. Alan adlarını köşeli parantez içinde yazın: [${t.v}]`,t.p);}
    throw ferr(`Beklenmeyen "${t.v}"`,t.p);
  }
  const e=eq();
  if(p<T.length)throw ferr(`Beklenmeyen "${T[p].v}" — eksik işleç veya fazladan parantez olabilir`,T[p].p);
  return e;
}
function rowRef(self,used){return(name,pos)=>{
  if(name===self)throw ferr('Alan kendisine başvuramaz',pos);
  const fd=S.fields.find(x=>x.name===name);
  if(!fd){if(name==='Kayıt Sayısı')throw ferr('[Kayıt Sayısı] yalnızca "Toplamlar üzerinden" hesaplamada kullanılabilir',pos);throw ferr(`"${name}" adlı alan bulunamadı`,pos);}
  if(used&&!used.includes(fd))used.push(fd);const i=fd.i;return r=>r[i];};}
function aggRef(deps,used){return(name,pos)=>{
  if(name==='Kayıt Sayısı'||name===COUNT_F){deps.push(-1);return A=>A.c;}
  const fd=S.fields.find(x=>x.name===name);
  if(!fd){const c=S.calc.find(c=>c.name===name&&c.level==='agg');if(c)throw ferr(`"${name}" toplamlar üzerinden hesaplanan bir alan; başka bir hesaplanan değerin içinde kullanılamaz`,pos);throw ferr(`"${name}" adlı alan bulunamadı`,pos);}
  if(fd.type!=='number')throw ferr(`"${name}" sayı alanı değil; toplamlar üzerinden hesaplamada yalnızca sayı alanları (ve [Kayıt Sayısı]) kullanılabilir`,pos);
  deps.push(fd.i);if(used&&!used.includes(fd))used.push(fd);const k=deps.length-1;return A=>A.dep[k];};}
function normCalc(d){d=d||{};return{name:String(d.name||'').trim(),formula:String(d.formula||'').trim(),level:d.level==='agg'?'agg':'row',type:['number','text','date'].includes(d.type)?d.type:'auto'};}
function applyCalcs(){
  const W=S.baseW||S.fields.length;
  if(S.fields.length>W)S.fields.length=W;
  for(const r of S.data)if(r.length>W)r.length=W;
  const errs=[];
  for(const c of S.calc){c.err=null;c.fn=null;c.deps=null;
    try{
      if(!c.name)throw ferr('Ad boş');
      if(S.fields.some(f=>f.name===c.name))throw ferr('Bu adda bir alan zaten var');
      if(c.level==='agg'){const deps=[];c.fn=compileFormula(c.formula,aggRef(deps));c.deps=deps;continue;}
      const fn=compileFormula(c.formula,rowRef(c.name));
      const idx=S.fields.length,N=S.data.length,vals=new Array(N);
      for(let k=0;k<N;k++){let v;try{v=fn(S.data[k]);}catch(e){v=null;}
        if(typeof v==='boolean')v=v?'DOĞRU':'YANLIŞ';else if(typeof v==='number'&&!isFinite(v))v=null;else if(v==='')v=null;vals[k]=v;}
      const type=c.type!=='auto'?c.type:(vals.every(v=>v==null||typeof v==='number')?'number':'text');
      for(let k=0;k<N;k++){const v=vals[k];S.data[k][idx]=v==null?null:type==='number'?fnum(v):type==='date'?fdate(v):String(v);}
      S.fields.push({name:c.name,i:idx,type,calc:c});
    }catch(e){c.err=e.message;errs.push(c.name+': '+e.message);}
  }
  return errs;
}
function cleanupLayout(){
  const ok=f=>!!fieldOf(f);
  for(const z of ['rows','cols','vals','filt'])S[z]=S[z].filter(it=>ok(it.f));
  for(const k in S.filters)if(!ok(k)||fieldOf(k).i<0)delete S.filters[k];
  for(const z of ['rows','cols'])S[z].forEach(it=>{const fd=fieldOf(it.f);if(fd.type==='date')it.grp=it.grp||'ym';else delete it.grp;});
  S.vals.forEach(v=>{const fd=fieldOf(v.f);if(!AGG_BY_TYPE[fd.type].includes(v.agg))v.agg=defAgg(fd);});
}
function upsertCalc(def,oldName){
  def=normCalc(def);
  if(!def.name)throw new Error('Alan için bir ad girin.');
  if(!def.formula)throw new Error('Formül girin.');
  if(def.name===COUNT_F||def.name==='Kayıt Sayısı')throw new Error('"Kayıt Sayısı" adı ayrılmıştır.');
  if(S.fields.some(f=>f.name===def.name&&!f.calc))throw new Error(`"${def.name}" adında bir veri alanı zaten var.`);
  if(S.calc.some(c=>c.name===def.name&&c.name!==oldName))throw new Error(`"${def.name}" adında bir hesaplanan alan zaten var.`);
  const prev=S.calc.slice();const idx=oldName!=null?S.calc.findIndex(c=>c.name===oldName):-1;
  S.calc=S.calc.slice();if(idx>=0)S.calc[idx]=def;else S.calc.push(def);
  if(oldName!=null&&oldName!==def.name){
    const fix=t=>t.split('['+oldName+']').join('['+def.name+']');
    S.calc=S.calc.map(c=>c===def?c:{...normCalc(c),formula:fix(c.formula)});
    for(const z of ['rows','cols','vals','filt'])S[z].forEach(it=>{if(it.f===oldName)it.f=def.name;});
    if(S.filters[oldName]){S.filters[def.name]=S.filters[oldName];delete S.filters[oldName];}
    S.hidden.clear();
  }
  if(S.data.length){applyCalcs();if(def.err){const m=def.err;S.calc=prev;applyCalcs();throw new Error(m);}cleanupLayout();}
  S.collapsed.clear();render();
  return def;
}
function removeCalc(name){
  S.calc=S.calc.filter(c=>c.name!==name);
  if(S.data.length){applyCalcs();cleanupLayout();}
  S.collapsed.clear();render();
}
function calcPreview(def,self){
  if(!def.formula.trim())return{html:'Formülü yazdıkça burada ilk kayıtlar üzerinde sonucu görürsünüz.'};
  if(!S.data.length)return{html:'Önizleme için veri yükleyin.'};
  try{
    const filt=compileFilters();
    if(def.level==='agg'){
      const deps=[],used=[];const fn=compileFormula(def.formula,aggRef(deps,used));
      const A={c:0,dep:new Float64Array(deps.length)};
      for(const r of S.data){if(!filt(r))continue;A.c++;for(let k=0;k<deps.length;k++){const di=deps[k];if(di>=0){const x=r[di];if(typeof x==='number')A.dep[k]+=x;}}}
      let v;try{v=fn(A);}catch(e){v=null;}
      const parts=used.map(f=>`${esc(f.name)} toplamı = ${nf(0,2).format(A.dep[deps.indexOf(f.i)])}`);
      return{ok:true,html:`<b>Formül geçerli.</b> Tüm veri için (filtreler uygulanmış) sonuç: <b>${typeof v==='number'&&isFinite(v)?nf(0,4).format(v):'(boş)'}</b><div class="small" style="margin-top:4px">${parts.join(' · ')}${deps.includes(-1)?(parts.length?' · ':'')+'Kayıt Sayısı = '+fmtInt(A.c):''}</div><div class="small" style="margin-top:4px">Tabloda her hücre kendi satır/sütun grubunun toplamlarıyla ayrı hesaplanır.</div>`};
    }
    const used=[];const fn=compileFormula(def.formula,rowRef(self,used));
    const recs=S.data.filter(filt).slice(0,6);
    const shown=used.slice(0,4);
    let h=`<b>Formül geçerli.</b> İlk ${recs.length} kayıt için sonuç:<table style="margin-top:6px"><tr>${shown.map(f=>`<th>${esc(f.name)}</th>`).join('')}<th>→ Sonuç</th></tr>`;
    for(const r of recs){let v;try{v=fn(r);}catch(e){v=null;}
      const out=v==null||v===''?'<span style="color:var(--faint)">(boş)</span>':typeof v==='boolean'?(v?'DOĞRU':'YANLIŞ'):typeof v==='number'?(def.type==='date'?fmtDate(v):nf(0,4).format(v)):esc(v);
      h+=`<tr>${shown.map(f=>`<td>${esc(fmtCell(r[f.i],f.type))}</td>`).join('')}<td><b>${out}</b></td></tr>`;}
    return{ok:true,html:h+'</table>'};
  }catch(e){return{err:true,html:esc(e.message)};}
}
function openCalc(name){
  if(!S.data.length){toast('Önce bir veri kaynağı yükleyin.');return;}
  const cur=name!=null?S.calc.find(c=>c.name===name):null;
  const d=cur?normCalc(cur):{name:'',formula:'',level:'row',type:'auto'};
  const fieldBtns=()=>{const q=($('[data-id=cFS]').value||'').toLocaleLowerCase('tr');
    return [{name:'Kayıt Sayısı',type:'count'},...S.fields.filter(f=>f.name!==name)].filter(f=>!q||f.name.toLocaleLowerCase('tr').includes(q))
      .map(f=>`<button data-ins="${esc('['+f.name+']')}" title="Formüle ekle"><span class="ft t-${f.type}">${TYPE_TAG[f.type]}</span>${esc(f.name)}</button>`).join('');};
  openModal(cur?'Hesaplanan alanı düzenle':'Yeni hesaplanan alan',`
    <div class="cgrid"><div class="cmain">
      <span class="fl">Alan adı</span><input class="inp" data-id="cName" value="${esc(d.name)}" placeholder="ör. Kâr Marjı %">
      <span class="fl" style="display:flex;align-items:center;gap:6px">Formül ${hq('hesaplanan','Formül yazımı')}</span>
      <textarea class="inp" data-id="cFormula" style="min-height:96px" spellcheck="false" placeholder="ör. [Tutar] - [Kâr]   veya   EĞER([Tutar] >= 50000; &quot;Büyük&quot;; &quot;Standart&quot;)">${esc(d.formula)}</textarea>
      <div class="small">Alanları <b>[köşeli parantez]</b> içinde yazın veya sağdaki listeden tıklayın. İşleçler: <code>+ - * / ^</code>, birleştirme <code>&amp;</code>, karşılaştırma <code>= &lt;&gt; &lt; &gt; &lt;= &gt;=</code>. Bağımsız değişkenleri <code>;</code> ile ayırın.</div>
      <span class="fl">Nasıl hesaplansın?</span>
      <label class="radio"><input type="radio" name="cLvl" value="row"${d.level==='row'?' checked':''}><span><b>Her kayıt için</b> — formül her satırda ayrı hesaplanır ve sonuç normal bir alan gibi Satırlar, Sütunlar, Değerler ve filtrelerde kullanılır. Örn. <code>[Adet] * [Birim Fiyat]</code>, <code>YIL([Tarih])</code></span></label>
      <label class="radio"><input type="radio" name="cLvl" value="agg"${d.level==='agg'?' checked':''}><span><b>Toplamlar üzerinden</b> — her hücrede, formüldeki alanların o hücreye düşen <i>toplamları</i> kullanılır. Oran ve yüzdeler için doğru yöntem budur. Yalnızca Değerler'de kullanılır. Örn. <code>[Kâr] / [Tutar] * 100</code>, <code>[Tutar] / [Kayıt Sayısı]</code></span></label>
      <div data-id="cTypeRow" style="display:flex;align-items:center;gap:8px;margin-top:8px"><span class="small">Sonuç türü</span><select data-id="cType" class="inp" style="width:auto;padding:4px 8px">
        <option value="auto">Otomatik</option><option value="number">Sayı</option><option value="text">Metin</option><option value="date">Tarih</option></select></div>
      <div data-id="cPrev" class="cprev"></div>
      <div class="frow" style="justify-content:flex-end;margin-top:14px">${cur?'<button class="btn" data-id="cDel" style="color:var(--danger);margin-right:auto">Sil</button>':''}<button class="btn" data-close>İptal</button><button class="btn pri" data-id="cSave">${cur?'Kaydet':'Ekle'}</button></div>
    </div><div class="cside">
      <span class="fl">Alanlar <small style="font-weight:400;color:var(--faint)">— eklemek için tıklayın</small></span>
      <input type="search" class="inp" data-id="cFS" placeholder="Alan ara…" style="padding:5px 8px">
      <div class="clist" data-id="cFields"></div>
      <span class="fl">Fonksiyonlar</span>
      <div class="clist" data-id="cFuncs" style="max-height:230px">${FDOC.map(f=>`<button data-ins="${esc(f.name)}(" title="${esc(f.desc)}${f.en?' · İngilizce adı: '+esc(f.en):''}"><span><b>${esc(f.sig)}</b><span class="fdesc">${esc(f.desc)}</span></span></button>`).join('')}</div>
    </div></div>`,true);
  const ta=$('[data-id=cFormula]'),pv=$('[data-id=cPrev]');$('[data-id=cType]').value=d.type;
  const lvl=()=>($$('input[name=cLvl]').find(x=>x.checked)||{}).value||'row';
  const cur3=()=>({name:$('[data-id=cName]').value.trim(),formula:ta.value,level:lvl(),type:$('[data-id=cType]').value});
  let t;const upd=()=>{clearTimeout(t);t=setTimeout(()=>{$('[data-id=cTypeRow]').style.display=lvl()==='agg'?'none':'flex';const r=calcPreview(cur3(),name!=null&&cur&&cur.level==='row'?name:$('[data-id=cName]').value.trim());pv.className='cprev'+(r.err?' err':'');pv.innerHTML=r.html;},140);};
  $('[data-id=cFields]').innerHTML=fieldBtns();
  $('[data-id=cFS]').addEventListener('input',()=>{$('[data-id=cFields]').innerHTML=fieldBtns();});
  $('[data-id=mBody]').addEventListener('click',e=>{const b=e.target.closest('[data-ins]');if(!b)return;ta.focus();ta.setRangeText(b.dataset.ins,ta.selectionStart,ta.selectionEnd,'end');upd();});
  ta.addEventListener('input',upd);$('[data-id=cName]').addEventListener('input',upd);$('[data-id=cType]').addEventListener('change',upd);$$('input[name=cLvl]').forEach(x=>x.addEventListener('change',upd));
  $('[data-id=cSave]').onclick=()=>{try{const dd=upsertCalc(cur3(),cur?name:null);closeModal();toast(`"${dd.name}" ${cur?'güncellendi':'eklendi'}.`+(!cur&&dd.level==='agg'?' Değerler bölgesine sürükleyin.':''));}
    catch(e){pv.className='cprev err';pv.innerHTML=esc(e.message);}};
  if(cur)$('[data-id=cDel]').onclick=()=>{removeCalc(name);closeModal();toast(`"${name}" silindi.`);};
  upd();setTimeout(()=>(cur?ta:$('[data-id=cName]')).focus(),30);
}


const HELP=[
 {id:'baslangic',t:'Başlarken',h:`<p>Pivot Stüdyo, bir veri tablosunu sürükle-bırak ile özetleyip <b>pivot tablo</b> veya <b>grafik</b> olarak görmenizi sağlar. Bütün hesaplama tarayıcınızda yapılır; veriniz hiçbir yere gönderilmez.</p>
  <ul><li><b>1. Veriyi yükleyin:</b> sağ üstteki <b>Veri Kaynağı</b> düğmesi veya dosyayı pencereye sürükleyip bırakma. <a data-ht="kaynak">Ayrıntılar</a></li>
  <li><b>2. Alanları yerleştirin:</b> soldaki listeden bir alanı tablonun <b>üstüne (Sütunlar)</b>, <b>soluna (Satırlar)</b> veya sol alttaki <b>Değerler</b> bölgesine sürükleyin. <a data-ht="duzen">Ayrıntılar</a></li>
  <li><b>3. Hesaplamayı seçin:</b> Değerler'deki bir alana tıklayıp Toplam, Ortalama, Adet vb. seçin. <a data-ht="degerler">Ayrıntılar</a></li>
  <li><b>4. Daraltın:</b> alanın yanındaki huni simgesiyle filtre uygulayın. <a data-ht="filtre">Ayrıntılar</a></li>
  <li><b>5. Görüntüleyin ve paylaşın:</b> Tablo / Grafik arasında geçin, raporu kaydedin veya Excel'e aktarın.</li></ul>
  <p>Ekrandaki <span class="hq" style="pointer-events:none">?</span> işaretleri sizi bu yardımın ilgili bölümüne götürür.</p>`},
 {id:'kaynak',t:'Veri kaynakları',h:`<p><b>Veri Kaynağı</b> penceresinde dört yol vardır:</p>
  <ul><li><b>Dosya:</b> Excel (.xlsx), CSV, TSV, TXT ve JSON. Birden fazla sayfası olan Excel dosyalarında sayfa seçmeniz istenir. Eski <code>.xls</code> biçimi desteklenmez; Excel'de .xlsx olarak kaydedin.</li>
  <li><b>Yapıştır:</b> Excel'de hücreleri başlık satırıyla birlikte kopyalayıp yapıştırın.</li>
  <li><b>Web / API:</b> JSON veya CSV döndüren bir adres. Gerekirse istek başlığı (ör. yetki anahtarı) ve JSON yolu (ör. <code>value</code>) girilebilir. Sunucu farklı bir adresteyse sayfaya CORS izni vermelidir.</li>
  <li><b>Örnek veri:</b> denemek için hazır satış verisi.</li></ul>
  <p>Ayırıcı (virgül, noktalı virgül, sekme), Türkçe karakter kodlaması, <code>1.234,56</code> biçimli sayılar ve <code>gg.aa.yyyy</code> tarihler otomatik tanınır. Aynı yapıda yeni bir veri yüklediğinizde mevcut düzeniniz korunur.</p>`},
 {id:'alanlar',t:'Alanlar ve veri türleri',h:`<p>Soldaki liste verinizdeki sütunlardır. Her alanın yanında türü yazar: <b>Abc</b> metin, <b>123</b> sayı, <b>Tar</b> tarih. <b>Kayıt Sayısı</b> her satırı bir sayan özel bir alandır.</p>
  <ul><li>Bir alanı <b>sürükleyip</b> Satırlar, Sütunlar veya Değerler bölgesine bırakın.</li>
  <li>Alana <b>tıklarsanız</b> hangi bölgeye ekleneceğini seçebileceğiniz bir menü açılır.</li>
  <li>Tür yanlış algılandıysa (ör. sipariş numaraları sayı sanıldıysa) menüdeki <b>Veri türü</b> bölümünden düzeltin.</li>
  <li>Alanın sağındaki <b>huni</b> simgesi filtre penceresini açar. <a data-ht="filtre">Filtreler</a></li>
  <li>Kullanılan alanlar kalın yazılır ve yanında mavi bir nokta görünür. Alan çoksa üstteki arama kutusunu kullanın.</li>
  <li>Var olan alanlardan formülle yeni alan üretmek için <b>＋ Hesaplanan Alan</b> düğmesini kullanın. <a data-ht="hesaplanan">Hesaplanan alanlar</a></li></ul>`},
 {id:'hesaplanan',t:'Hesaplanan alanlar',h:`<p>Mevcut alanlardan formülle yeni alanlar türetebilirsiniz. Alan listesinin üstündeki <b>＋ Hesaplanan Alan</b> düğmesine basın, bir ad ve formül girin. Hesaplanan alanlar listede <b>ƒx</b> işaretiyle "Hesaplanan alanlar" başlığı altında görünür; tıklayarak düzenleyebilir veya silebilirsiniz.</p>
  <p><b>İki hesaplama şekli vardır:</b></p>
  <ul><li><b>Her kayıt için:</b> formül verideki her satırda ayrı hesaplanır, sonuç sıradan bir alan olur (Satırlar, Sütunlar, Değerler, filtre). Örnekler: <code>[Adet] * [Birim Fiyat]</code>, <code>[Tutar] - [Kâr]</code>, <code>EĞER([Tutar] >= 50000; "Büyük"; "Standart")</code>, <code>YIL([Tarih])</code>, <code>GÜNFARK([Sipariş Tarihi]; [Teslim Tarihi])</code>.</li>
  <li><b>Toplamlar üzerinden:</b> tablodaki her hücrede, formüldeki alanların <i>o hücreye düşen toplamları</i> kullanılır. Oranlar ve yüzdeler için doğru sonuç budur: kâr marjı her satırın marjının ortalaması değil, toplam kârın toplam tutara oranıdır. Örnekler: <code>[Kâr] / [Tutar] * 100</code>, <code>[Tutar] / [Kayıt Sayısı]</code> (sipariş başına ortalama). Bu alanlar yalnızca <b>Değerler</b>'e konabilir ve yalnızca sayı alanlarını kullanabilir.</li></ul>
  <p><b>Yazım kuralları:</b> alan adları <code>[köşeli parantez]</code> içinde; metinler <code>"tırnak"</code> içinde; bağımsız değişkenler <code>;</code> ile ayrılır (<code>,</code> da kabul edilir); ondalık ayırıcı nokta (<code>0.18</code>). İşleçler: <code>+ - * / ^ %</code>, metin birleştirme <code>&amp;</code>, karşılaştırma <code>= &lt;&gt; &lt; &gt; &lt;= &gt;=</code>. <code>DOĞRU</code>, <code>YANLIŞ</code>, <code>BOŞ</code> sabitleri kullanılabilir.</p>
  <p><b>Boş değerler ve hatalar:</b> boş bir alanla yapılan hesap boş sonuç verir; sıfıra bölme de boş sonuç verir (bunun yerine <code>BÖL([a]; [b]; 0)</code> kullanabilirsiniz). Fonksiyon adları Türkçe veya İngilizce yazılabilir (<code>EĞER</code> / <code>IF</code>); Türkçe karakter olmadan da tanınır (<code>EGER</code>).</p>
  <p><b>Fonksiyonlar:</b></p><ul>${FDOC.map(f=>`<li><code>${esc(f.sig)}</code> — ${esc(f.desc)}</li>`).join('')}</ul>
  <p>Formül penceresi yazdıkça hatayı ve ilk kayıtlardaki sonucu gösterir. Veri yenilendiğinde hesaplanan alanlar otomatik yeniden hesaplanır; formüldeki bir alan yeni veride yoksa alan ⚠ ile işaretlenir. Hesaplanan alanlar raporlarla birlikte kaydedilir.</p>`},
 {id:'duzen',t:'Satırlar ve sütunlar',h:`<p>Tablonun <b>solundaki</b> bölge satır başlıklarını, <b>üstündeki</b> bölge sütun başlıklarını belirler.</p>
  <ul><li>Bir bölgeye birden fazla alan koyarak iç içe gruplar oluşturursunuz (ör. Bölge › Kategori). Sırayı alanları sürükleyerek değiştirin.</li>
  <li>Bir alanı bölgeden çıkarmak için yanındaki <b>×</b> işaretine basın veya soldaki alan listesine geri sürükleyin.</li>
  <li><b>⇄ Satır ↔ Sütun</b> düğmesi iki bölgeyi yer değiştirir.</li>
  <li>Bölgedeki bir alana tıklayarak <a data-ht="siralama">sıralama</a>, <a data-ht="tarih">tarih gruplama</a> ve filtre seçeneklerine ulaşırsınız.</li></ul>`},
 {id:'degerler',t:'Değerler ve özetleme',h:`<p><b>Değerler</b> bölgesindeki alanlar tablonun hücrelerinde hesaplanır. Alana tıklayıp <b>Özetleme</b> türünü seçin:</p>
  <ul><li><b>Toplam, Ortalama, En Küçük, En Büyük:</b> sayı alanları için.</li><li><b>Adet:</b> boş olmayan değerlerin sayısı.</li><li><b>Farklı Adet:</b> birbirinden farklı değerlerin sayısı (ör. kaç farklı müşteri).</li></ul>
  <p>Aynı alanı birden fazla kez ekleyebilirsiniz (ör. Toplam Tutar ve Ortalama Tutar); menüdeki <b>Bu değeri çoğalt</b> bunu kolaylaştırır. Değerler boşsa tablo kayıt sayısını gösterir.</p>`},
 {id:'gosterim',t:'Değeri gösterme',h:`<p>Değerler'deki alanın menüsündeki <b>Değeri göster</b> seçeneği:</p>
  <ul><li><b>% Genel Toplam:</b> her hücre tüm toplamın yüzde kaçı.</li><li><b>% Satır Toplamı:</b> satır içindeki pay (ör. bir bölgenin satışlarının yıllara dağılımı).</li><li><b>% Sütun Toplamı:</b> sütun içindeki pay (ör. 2025 satışlarının bölgelere dağılımı).</li></ul>
  <p><b>Birikimli toplam:</b> satır veya sütun ekseninde, geçerli sıralamaya göre hücre değerlerini toplar. İç içe gruplarda her üst grup için yeniden başlar. Genel toplamlar birikimli değildir; eksen yoksa normal değer gösterilir. En anlamlı sonucu Toplam ve Adet ile verir.</p>`},
 {id:'tarih',t:'Tarih gruplama',h:`<p>Satırlara veya sütunlara bir <b>tarih</b> alanı koyduğunuzda alana tıklayıp gruplamayı seçebilirsiniz: <b>Yıl</b>, <b>Yıl-Çeyrek</b>, <b>Yıl-Ay</b>, <b>Ay</b> (yıllardan bağımsız; mevsimsellik için), <b>Gün</b>, <b>Haftanın Günü</b>. Seçilen gruplama alanın yanında küçük bir etiket olarak görünür.</p>`},
 {id:'siralama',t:'Sıralama',h:`<p>Satır veya sütundaki alana tıklayıp sıralamayı seçin: <b>A → Z</b>, <b>Z → A</b> veya <b>değere göre</b> (ilk değer alanının toplamına göre büyükten küçüğe / küçükten büyüğe). Değere göre sıralama "en çok satan bölgeler" gibi sorular için idealdir. Sayılar ve tarihler doğal sırayla dizilir.</p>`},
 {id:'filtre',t:'Filtreler',h:`<p>Filtre için alan listesinde alanın üzerine gelip <b>huni</b> simgesine tıklayın (bölgelerdeki alanların menüsünde de <b>Filtrele…</b> vardır).</p>
  <ul><li><b>Değer listesi:</b> görmek istediğiniz değerleri işaretleyin veya bir değerin yanındaki <b>Yalnızca</b> düğmesiyle sadece onu seçin. Arama kutusu, <b>Tümünü seç / Hiçbirini seçme / Tersine çevir</b> kısayolları vardır. Yanlardaki sayılar diğer filtreler uygulandıktan sonraki kayıt sayısıdır.</li>
  <li><b>Aralık:</b> çok sayıda farklı değeri olan sayı ve tarih alanlarında en az / en çok sınırı girilir.</li></ul>
  <p>Filtre penceresi ekranın ortasında açılır ve iki sekmesi vardır:</p>
  <ul><li><b>Değer listesi:</b> görmek istediğiniz değerleri işaretleyin.</li>
  <li><b>Koşul:</b> bir işleç seçin:
    <ul><li><b>IN</b> — listedeki değerlerden biri olanlar. Değerleri her satıra bir tane yazın veya Excel'den bir sütun yapıştırın; <code>Ege; Marmara</code> veya SQL'deki gibi <code>('Ege', 'Marmara')</code> da yazılabilir. Boş kayıtlar için <code>(Boş)</code> ekleyin. Veride bulunmayan değerler pencerede kırmızıyla listelenir.</li>
    <li><b>NOT IN</b> — listedekiler dışındaki tüm kayıtlar.</li>
    <li><b>=, ≠, içerir, içermez, ile başlar, ile biter</b> — metin alanları için.</li>
    <li><b>&gt;, ≥, &lt;, ≤, arasında</b> — sayı ve tarih alanları için (tarihler gün düzeyinde karşılaştırılır).</li>
    <li><b>Boş / Boş değil</b>.</li></ul>
    Karşılaştırmalar büyük/küçük harfe duyarsızdır. Pencerenin altında, filtreyle kaç kayıt kalacağı anında gösterilir. <b>Değer listesinde işaretlileri buraya al</b> bağlantısı, listede seçtiklerinizi IN listesine aktarır.</li></ul>
  <p>Etkin filtreler tablonun üstündeki çubukta (ör. <i>Bölge: IN (Ege, Marmara)</i>) listelenir; tıklayarak düzenleyebilir, <b>×</b> ile kaldırabilirsiniz. Filtreli alanların huni simgesi mavi görünür.</p>`},
 {id:'tablo',t:'Tablo görünümü',h:`<ul><li><b>Toplamlar:</b> en alttaki Genel Toplam satırı ve sağdaki Toplam sütunu.</li><li><b>Ara toplamlar:</b> her grubun altındaki Toplam satırı.</li>
  <li><b>Isı haritası:</b> hücreleri değerine göre renklendirir; büyük ve küçük değerler bir bakışta görünür.</li>
  <li><b>Koşullu biçimlendirme…:</b> renk ölçekleri, veri çubukları, simgeler ve kurallar. <a data-ht="kosullu">Koşullu biçimlendirme</a></li><li><b>Ondalık:</b> gösterilecek ondalık basamak sayısı.</li>
  <li>Grup adının yanındaki <b>▾ / ▸</b> ile grupları daraltıp açın; daraltılmış grup tek satırda toplamını gösterir.</li><li>Bir hücreye tıklayınca o sayıyı oluşturan kayıtlar açılır. <a data-ht="detay">Detay</a></li></ul>
  <p>Tabloda en fazla 3.000 satır gösterilir; tamamı için Excel'e aktarın.</p>`},
 {id:'kosullu',t:'Koşullu biçimlendirme',h:`<p>Tablo sekmesindeki <b>Koşullu biçimlendirme…</b> düğmesi, Excel'deki gibi değer hücrelerini değerlerine göre biçimlendirir. Dört kural türü vardır:</p>
  <ul><li><b>Renk ölçeği:</b> en düşükten en yükseğe 2 veya 3 renkli geçiş (orta renk medyana denk gelir). Hazır ölçekler: yüksek yeşil/düşük kırmızı, tersi, beyaz → yeşil, beyaz → kırmızı, mavi–beyaz–kırmızı, beyaz → mavi; renkleri kendiniz de seçebilirsiniz.</li>
  <li><b>Veri çubuğu:</b> hücrenin içinde değerle orantılı çubuk; negatif değerler ayrı renkte. İsterseniz yalnızca çubuk gösterilir.</li>
  <li><b>Simge kümesi:</b> oklar ▲▶▼, trafik ışıkları, işaretler ✔!✖, bayraklar, yıldızlar. Eşikler <i>aralığın yüzdesi</i> (varsayılan: üst %33, orta, alt %33) veya <i>sayı</i> olarak verilir; "düşük iyidir" durumları için sıra ters çevrilebilir.</li>
  <li><b>Hücre kuralı:</b> büyüktür, küçüktür, arasında, eşittir, <b>ilk N</b>, <b>son N</b>, <b>ilk %N</b>, ortalamanın üstü/altı. Biçim olarak Excel'deki hazır dolgular (açık kırmızı, sarı, yeşil), kırmızı/yeşil metin, kalın veya özel dolgu/metin rengi seçilir.</li></ul>
  <p><b>Uygulanacak değer:</b> tüm değer alanları veya yalnızca biri (ör. sadece "Toplam: Kâr"). <b>Her sütunu ayrı değerlendir</b> işaretlenirse her sütun (ör. her yıl) kendi en düşük/en yüksek değerine göre renklenir. Varsayılan olarak toplam ve ara toplam hücreleri hariç tutulur; istenirse dahil edilir.</p>
  <p><b>Öncelik:</b> kurallar listede yukarıdan aşağıya uygulanır; aynı özelliği (ör. dolgu) iki kural değiştiriyorsa üstteki geçerlidir. ↑↓ ile sırayı değiştirin, kutucukla bir kuralı geçici olarak kapatın. Düzenleme sırasında önizleme, tablonuzdaki gerçek değerlerle gösterilir.</p>
  <p>Kurallar görünümlerle birlikte kaydedilir ve tablo panoya eklendiğinde orada da korunur. Excel'e aktarırken değerler aktarılır, biçimler aktarılmaz.</p>`},
 {id:'grafik',t:'Grafikler',h:`<p><b>Grafik</b> sekmesi, tablodaki satırları kategori, sütunları seri olarak çizer.</p>
  <ul><li><b>Sütun (gruplu):</b> kategorileri karşılaştırma. <b>Yığılmış</b> ve <b>%100 yığılmış:</b> parçaların toplama katkısı.</li>
  <li><b>Çubuk (yatay):</b> uzun adlı veya çok sayıda kategori. <b>Çizgi / Alan:</b> zaman içindeki değişim (satırlara bir tarih alanı koyun).</li>
  <li><b>Pasta / Halka:</b> tek serinin payları; en fazla 8 dilim, kalanı "Diğer" olur.</li>
  <li><b>Sütun + çizgi</b>, <b>ağaç haritası</b> ve <b>ısı haritası</b> da vardır. Renkler, başlık, eksenler, sayı biçimi ve hedef çizgisi için <b>Tasarım…</b> düğmesini kullanın. <a data-ht="tasarim">Grafik tasarımı</a></li>
  <li>Hazırladığınız grafiği <b>＋ Panoya ekle</b> ile bir panoya sabitleyebilirsiniz. <a data-ht="pano">Panolar</a></li></ul>
  <p>Fareyle üzerine gelince değerler görünür. Açıklamadaki (lejant) bir seriye tıklayarak gizleyip gösterebilirsiniz. <b>En fazla kategori</b> sınırı grafiği okunur tutar; daraltılmış gruplar grafikte de tek kategori olur. En fazla 8 seri çizilir.</p>`},
 {id:'pano',t:'Panolar',h:`<p><b>Pano</b> sekmesi, Pivot'a yüklenen veriden oluşturulan grafikleri, KPI kartlarını, tabloları ve notları tek sayfada toplar. Ayrı bir veri kaynağı yoktur; panolar her zaman Pivot'taki güncel veriyi kullanır (hesaplanan alanlar dahil).</p>
  <ul><li><b>Başlamak:</b> <b>Veriden otomatik pano oluştur</b> verinizdeki tarih, sayı ve kategori alanlarına bakarak KPI kartları, eğilim grafiği, dağılım grafikleri ve özet tablosu hazırlar. Ya da boş bir pano açıp <b>＋ Bileşen</b> ile ekleyin.</li>
  <li><b>Bileşen türleri:</b> <b>Grafik</b> (11 tür), <b>KPI kartı</b> (büyük sayı, önceki döneme göre değişim, hedefe ulaşma çubuğu, eğilim çizgisi), <b>Tablo</b> (pivot tablo, ısı haritası) ve <b>Metin</b> (başlık, not; <code>**kalın**</code>).</li>
  <li><b>Pivottan eklemek:</b> Tablo veya Grafik sekmesinde hazırladığınız görünümü <b>＋ Panoya ekle</b> ile panoya sabitleyin. Bileşendeki tablo simgesi (<b>Pivotta aç</b>) ise bileşeni pivotta açar.</li>
  <li><b>Düzenle modu:</b> bileşenleri başlığından tutup başka bir bileşenin üzerine sürükleyerek sıralayın; sağ alt köşeden sürükleyerek boyutlandırın; çoğaltın veya silin. Bitince <b>Düzenlemeyi bitir</b>.</li>
  <li><b>Dilimleyiciler:</b> seçtiğiniz alanlar panonun üstünde düğme olarak görünür ve <b>tüm bileşenleri</b> birlikte süzer. Metin alanlarında değer seçilir; tarih alanlarında aralık girilir veya <i>Son yıl, Son 12 ay</i> gibi hazır aralıklar kullanılır.</li>
  <li><b>Çapraz filtre:</b> bir grafikte bir sütuna, dilime veya kutuya tıkladığınızda diğer bileşenler o değere göre süzülür; tıklanan grafikte seçim vurgulanır. Tekrar tıklayarak veya üstteki <b>Seçim ×</b> düğmesiyle kaldırın.</li>
  <li><b>Pivot filtrelerini uygula:</b> işaretlenirse Pivot görünümündeki filtreler panoya da uygulanır.</li>
  <li><b>Birden fazla pano:</b> listeden panolar arasında geçin, <b>＋ Yeni pano</b> oluşturun. <b>Pano ▾</b> menüsünde yeniden adlandırma, çoğaltma, silme ve dosyaya aktarma/dosyadan yükleme vardır.</li>
  <li><b>PNG:</b> panoyu tek bir resim olarak indirir.</li></ul>
  <p>Panolar otomatik kaydedilir (varsayılan olarak bu tarayıcıda). Veri saklanmaz; aynı alan adlarına sahip güncel bir veri yüklediğinizde panolar yeni veriyle çizilir.</p>`},
 {id:'tasarim',t:'Grafik tasarımı',h:`<p>Grafik sekmesinde <b>Tasarım…</b> düğmesi, panoda ise bileşen düzenleyicisi şu seçenekleri sunar:</p>
  <ul><li><b>Grafik türleri:</b> sütun (gruplu, yığılmış, %100), yatay çubuk, çizgi, alan, <b>sütun + çizgi</b> (ilk değer sütun, diğerleri çizgi), pasta, halka, <b>ağaç haritası</b> (payları alan olarak gösterir) ve <b>ısı haritası</b> (satır × sütun tablosunu renk yoğunluğuyla gösterir).</li>
  <li><b>Başlık ve alt başlık</b>, başlığı gizleme.</li>
  <li><b>Renk paleti:</b> Tema, Okyanus, Gün batımı, Kurumsal, Toprak veya seçtiğiniz bir rengin tonları.</li>
  <li><b>Açıklama</b> (lejant) üstte, altta veya gizli; <b>değer etiketleri</b>, <b>ızgara çizgileri</b>, <b>yumuşak çizgi</b>, <b>noktalar</b>.</li>
  <li><b>Sayı biçimi:</b> ondalık basamak, önek/sonek (ör. <code>₺</code>, <code> adet</code>), kısa sayılar (1,2 Mn).</li>
  <li><b>Eksenler:</b> eksen başlıkları, değer ekseninin en az/en çok sınırları.</li>
  <li><b>Hedef çizgisi:</b> bir değer ve etiket girerek grafiğe kesikli hedef çizgisi ekleyin.</li></ul>
  <p>Tasarım seçenekleri görünümlerle ve panolarla birlikte kaydedilir. Grafik PNG/SVG olarak indirildiğinde tasarım korunur.</p>`},
 {id:'detay',t:'Hücre detayı',h:`<p>Tablodaki herhangi bir sayıya tıkladığınızda o sayıyı oluşturan kayıtlar listelenir (ilk 1.000 kayıt). Bu listeyi <b>Excel'e aktar</b> ile indirebilirsiniz. Toplam hücreleri tüm grubun kayıtlarını gösterir.</p>`},
 {id:'rapor',t:'Görünümleri kaydetme ve geri getirme',h:`<p>Üst çubuktaki <b>Görünümler</b> menüsü, hazırladığınız <b>düzeni</b> bir adla saklar ve tek tıkla geri getirir. <b>Veri kaydedilmez</b>; yalnızca şunlar saklanır: satır ve sütun alanları, değerler ve özetleme türleri, filtreler (IN listeleri dahil), hesaplanan alanlar, sıralama ve tarih gruplama, daraltılmış gruplar, gizlenen grafik serileri, tablo/grafik seçimi ve seçenekleri.</p>
  <ul><li><b>Geçerli görünümü kaydet…</b> — ad verin; aynı ad varsa üzerine yazılır. Uygulanan görünümün adı en alttaki durum çubuğunda görünür.</li>
  <li>Menüdeki listeden bir görünüme tıklayınca düzen geri gelir. Yeni veride bulunmayan alanlar atlanır ve size bildirilir.</li>
  <li><b>Varsayılan görünüm:</b> işaretlenen görünüm, düzen boşken veri yüklendiğinde otomatik uygulanır.</li>
  <li><b>Görünümleri yönet…</b> — uygula, varsayılan yap, sil, dosyaya aktar (.json) veya dosyadan yükle. Görünümü başka bir kişiye ya da bilgisayara taşımak için dosyayı kullanın.</li>
  <li><b>Görünümü sıfırla</b> — tüm alanları ve filtreleri kaldırır.</li></ul>
  <p>Görünümler varsayılan olarak bu tarayıcıda saklanır. Uygulamanıza gömülü kullanımda geliştirici, görünümlerin sunucuda (ör. kullanıcıya özel) saklanmasını sağlayabilir.</p>`},
 {id:'disa',t:'Dışa aktarma',h:`<ul><li><b>Pivot tabloyu Excel'e (.xlsx):</b> ekrandaki tablo, başlıkları ve toplamlarıyla (daraltılmış gruplar dahil).</li><li><b>CSV:</b> Türkçe Excel'in açabileceği noktalı virgüllü biçim.</li>
  <li><b>Grafik PNG / SVG:</b> önce Grafik sekmesine geçin. PNG sunumlar için, SVG kalite kaybı olmadan büyütülebilir.</li><li><b>Filtrelenmiş ham veri:</b> filtrelerden geçen tüm kayıtlar.</li></ul>`},
 {id:'gorunum',t:'Panel ve temalar',h:`<ul><li><b>Panel</b> düğmesi (araç çubuğunun solunda) soldaki Alanlar ve Değerler bölümünü gizler; tablo ve grafik için daha fazla yer açılır. Tekrar basınca geri gelir.</li>
  <li><b>Tema</b> düğmesinden dört görünümden birini seçin: <b>Açık</b>, <b>Koyu</b>, <b>Lacivert (kurumsal)</b> ve <b>Kum (sıcak)</b>. Seçiminiz bu tarayıcıda hatırlanır; grafik renkleri de temaya uyar.</li></ul>`},
 {id:'ipucu',t:'İpuçları',h:`<ul><li><kbd>Esc</kbd> açık menüyü, pencereyi veya bu yardımı kapatır.</li><li>Bir dosyayı doğrudan uygulamanın üzerine sürükleyip bırakarak yükleyebilirsiniz.</li>
  <li>Durum çubuğu (en altta) filtre sonrası kayıt sayısını ve tablonun boyutunu gösterir.</li><li>Çok büyük tablolar yerine önce üst düzey bir alanla başlayıp grupları açarak ilerleyin; bu hem hızlı hem okunaklıdır.</li>
  <li>Sayı gibi görünen kodlar (sipariş no, malzeme no) toplanmasın diye türlerini <b>Metin</b> yapın.</li></ul>`}
];
const hq=(t,title)=>`<button class="hq" data-help="${t}" title="Yardım${title?': '+title:''}">?</button>`;
function buildHelp(){const box=$('[data-id=help]');if(box._built)return;box._built=1;
  $('[data-id=hNav]').innerHTML=HELP.map(x=>`<a data-ht="${x.id}">${esc(x.t)}</a>`).join('');
  $('[data-id=hBody]').innerHTML=HELP.map(x=>`<section data-hs="${x.id}"><h3>${esc(x.t)}</h3>${x.h}</section>`).join('');
  $('[data-id=hSearch]').addEventListener('input',()=>{const q=$('[data-id=hSearch]').value.trim().toLocaleLowerCase('tr');
    $$('[data-hs]').forEach(sec=>{sec.hidden=!!q&&!sec.textContent.toLocaleLowerCase('tr').includes(q);});});
  box.addEventListener('click',e=>{if(e.target===box||e.target.closest('[data-hclose]')){box.hidden=true;return;}
    const a=e.target.closest('[data-ht]');if(a){openHelp(a.dataset.ht);}});
}
function openHelp(id){
  buildHelp();closePop();const box=$('[data-id=help]');box.hidden=false;
  $('[data-id=hSearch]').value='';$$('[data-hs]').forEach(x=>x.hidden=false);
  const sec=$(`[data-hs="${id}"]`)||$('[data-hs]');
  $$('[data-ht]').forEach(a=>a.classList.toggle('on',a.dataset.ht===sec.dataset.hs));
  $$('[data-hs]').forEach(x=>x.classList.toggle('hl',x===sec));
  const hb=$('[data-id=hBody]');hb.scrollTop=Math.max(0,sec.offsetTop-6);
}

/* ============================== Ayrıştırma ============================== */
function parseNum(s){
  if(typeof s==='number')return isFinite(s)?s:null;
  if(typeof s!=='string')return null;
  let t=s.trim().replace(/[\s ₺$€£%]/g,'').replace(/^TL|TL$/i,'');
  if(!t||!/^[-+(]?[\d.,]+\)?$/.test(t)||!/\d/.test(t))return null;
  let neg=false;if(t[0]==='('&&t.endsWith(')')){neg=true;t=t.slice(1,-1);}
  const lc=t.lastIndexOf(','),ld=t.lastIndexOf('.');
  if(lc>-1&&ld>-1){t=lc>ld?t.replace(/\./g,'').replace(',','.'):t.replace(/,/g,'');}
  else if(lc>-1){t=(t.match(/,/g).length>1)?t.replace(/,/g,''):t.replace(',','.');}
  else if(ld>-1&&t.match(/\./g).length>1)t=t.replace(/\./g,'');
  const n=Number(t);if(!isFinite(n))return null;return neg?-n:n;
}
function parseDate(s){
  if(s instanceof Date)return isNaN(s)?null:s.getTime();
  if(typeof s!=='string')return null;
  const t=s.trim();let m;
  const mk=(y,mo,d,h,mi,se)=>{if(mo<1||mo>12||d<1||d>31||y<1000||y>9999)return null;return Date.UTC(y,mo-1,d,+h||0,+mi||0,+se||0);};
  if((m=t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T ](\d{1,2}):(\d{2})(?::(\d{2}))?)?/)))return mk(+m[1],+m[2],+m[3],m[4],m[5],m[6]);
  if((m=t.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$/)))return mk(+m[3],+m[2],+m[1],m[4],m[5],m[6]);
  if((m=t.match(/^\/Date\((-?\d+)/)))return +m[1];
  return null;
}
function inferType(rows,i){
  let n=0,num=0,dt=0,lead=false;
  for(const r of rows){const v=r[i];if(v==null||v==='')continue;if(++n>4000)break;
    if(typeof v==='number'){num++;continue;}
    if(v instanceof Date){dt++;continue;}
    if(typeof v==='boolean')continue;
    const s=String(v).trim();
    if(parseDate(s)!==null){dt++;continue;}
    if(parseNum(s)!==null){num++;if(/^-?0\d/.test(s))lead=true;}
  }
  if(!n)return 'text';
  if(!lead&&num/n>=0.95)return 'number';
  if(dt/n>=0.95)return 'date';
  return 'text';
}
function conv(v,type){
  if(v==null||v==='')return null;
  if(type==='number')return parseNum(typeof v==='number'?v:String(v));
  if(type==='date')return parseDate(v instanceof Date?v:String(v));
  if(v instanceof Date)return fmtDate(v.getTime());
  const s=String(v).trim();return s===''?null:s;
}
function decodeText(buf){
  let t=new TextDecoder('utf-8').decode(buf);
  if(t.includes('\uFFFD')){try{t=new TextDecoder('windows-1254').decode(buf);}catch(e){}}
  return t.replace(/^﻿/,'');
}
function detectDelim(t){
  const line=t.slice(0,t.indexOf('\n')>-1?t.indexOf('\n'):t.length);
  let best=',',bc=-1;
  for(const d of ['\t',';',',','|']){let c=0,q=false;for(const ch of line){if(ch==='"')q=!q;else if(!q&&ch===d)c++;}if(c>bc){bc=c;best=d;}}
  return best;
}
function parseCSV(t,d){
  const rows=[];let row=[],f='',q=false,i=0;const n=t.length;
  while(i<n){
    const c=t[i];
    if(q){if(c==='"'){if(t[i+1]==='"'){f+='"';i+=2;continue;}q=false;i++;continue;}
      const j=t.indexOf('"',i);if(j===-1){f+=t.slice(i);i=n;continue;}f+=t.slice(i,j);i=j;continue;}
    if(c==='"'&&f===''){q=true;i++;continue;}
    if(c===d){row.push(f);f='';i++;continue;}
    if(c==='\r'){i++;continue;}
    if(c==='\n'){row.push(f);rows.push(row);row=[];f='';i++;continue;}
    f+=c;i++;
  }
  if(f!==''||row.length){row.push(f);rows.push(row);}
  return rows.filter(r=>r.length>1||(r[0]||'').trim()!=='');
}
function fromRows(name,rows,hasHeader){
  rows=rows.filter(r=>r&&r.some(v=>v!=null&&v!==''));
  if(!rows.length)throw new Error('Veri bulunamadı.');
  const w=Math.max(...rows.slice(0,500).map(r=>r.length),rows[0].length);
  const headers=hasHeader?rows[0].map(h=>h==null?'':String(h)):Array.from({length:w},(_,i)=>'Sütun '+(i+1));
  const body=rows.slice(hasHeader?1:0);
  setData(name,headers,body,w);
}
function flatten(o,p,r,depth){
  if(o&&typeof o==='object'&&!Array.isArray(o)&&!(o instanceof Date)){
    for(const k in o){const v=o[k];
      if(v&&typeof v==='object'&&!Array.isArray(v)&&depth<3)flatten(v,p+k+'.',r,depth+1);
      else r[p+k]=Array.isArray(v)?JSON.stringify(v):(v&&typeof v==='object'?JSON.stringify(v):v);}
  }else r[p||'Değer']=o;
}
function findArray(j,path){
  if(path){for(const k of path.split('.').filter(Boolean)){j=j?.[k];}if(!Array.isArray(j))throw new Error('Belirtilen JSON yolunda dizi bulunamadı: '+path);return j;}
  if(Array.isArray(j))return j;
  const q=[j];
  while(q.length){const o=q.shift();if(o&&typeof o==='object'){for(const k in o){if(Array.isArray(o[k])&&o[k].length)return o[k];if(o[k]&&typeof o[k]==='object')q.push(o[k]);}}}
  throw new Error('JSON içinde kayıt dizisi bulunamadı.');
}
function fromJSON(name,j,path){
  const arr=findArray(j,path);
  if(!arr.length)throw new Error('Dizi boş.');
  if(Array.isArray(arr[0])){fromRows(name,arr,true);return;}
  const keys=[],ks=new Set();
  const flat=arr.map(o=>{const r={};flatten(o,'',r,0);for(const k in r)if(!ks.has(k)){ks.add(k);keys.push(k);}return r;});
  setData(name,keys,flat.map(r=>keys.map(k=>r[k]??null)),keys.length);
}
function loadText(name,text,hasHeader=true,jsonPath=''){
  const t=text.trim();
  if(!t)throw new Error('Metin boş.');
  if(t[0]==='['||t[0]==='{'){
    let j;try{j=JSON.parse(t);}catch(e){j=null;}
    if(j!==null){fromJSON(name,j,jsonPath);return;}
  }
  fromRows(name,parseCSV(t,detectDelim(t)),hasHeader);
}

/* ============================== XLSX okuyucu (bağımlılıksız) ============================== */
function unzip(buf){
  const dv=new DataView(buf),u8=new Uint8Array(buf);
  let e=buf.byteLength-22;while(e>=0&&dv.getUint32(e,true)!==0x06054b50)e--;
  if(e<0)throw new Error('Geçerli bir .xlsx dosyası değil. (Eski .xls biçimi desteklenmez; Excel\'de .xlsx olarak kaydedin.)');
  const n=dv.getUint16(e+10,true);let off=dv.getUint32(e+16,true);
  const files={},td=new TextDecoder();
  for(let i=0;i<n;i++){
    if(dv.getUint32(off,true)!==0x02014b50)break;
    const method=dv.getUint16(off+10,true),csize=dv.getUint32(off+20,true),nl=dv.getUint16(off+28,true),el=dv.getUint16(off+30,true),cl=dv.getUint16(off+32,true),lo=dv.getUint32(off+42,true);
    files[td.decode(u8.subarray(off+46,off+46+nl))]={method,csize,lo};off+=46+nl+el+cl;
  }
  return{async get(name){
    const k=Object.keys(files).find(f=>f.toLowerCase()===name.toLowerCase());if(!k)return null;
    const f=files[k];const st=f.lo+30+dv.getUint16(f.lo+26,true)+dv.getUint16(f.lo+28,true);
    const data=u8.subarray(st,st+f.csize);
    if(f.method===0)return data;
    if(typeof DecompressionStream==='undefined')throw new Error('Tarayıcınız sıkıştırılmış dosya açmayı desteklemiyor; güncel Chrome/Edge kullanın.');
    const s=new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Uint8Array(await new Response(s).arrayBuffer());
  }};
}
async function readXlsx(buf){
  const z=unzip(buf),td=new TextDecoder();
  const txt=async n=>{const b=await z.get(n);return b?td.decode(b):null;};
  const P=s=>new DOMParser().parseFromString(s,'application/xml');
  const T=(d,tag)=>[...d.getElementsByTagNameNS('*',tag)];
  const wbx=await txt('xl/workbook.xml');if(!wbx)throw new Error('Çalışma kitabı okunamadı.');
  const wb=P(wbx);
  const rels={};const rx=await txt('xl/_rels/workbook.xml.rels');
  if(rx)T(P(rx),'Relationship').forEach(r=>rels[r.getAttribute('Id')]=r.getAttribute('Target'));
  const RNS='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const sheets=T(wb,'sheet').map(s=>{const id=s.getAttributeNS(RNS,'id')||s.getAttribute('r:id');let t=(rels[id]||'').replace(/^\//,'').replace(/^xl\//,'');return{name:s.getAttribute('name'),path:'xl/'+t};});
  const wbPr=T(wb,'workbookPr')[0];const d1904=wbPr&&/^(1|true)$/.test(wbPr.getAttribute('date1904')||'');
  const base=d1904?Date.UTC(1904,0,1):Date.UTC(1899,11,30);
  let ss=[];const ssx=await txt('xl/sharedStrings.xml');
  if(ssx)ss=T(P(ssx),'si').map(si=>T(si,'t').filter(t=>t.parentNode.localName!=='rPh').map(t=>t.textContent).join(''));
  const dateXf=[];const stx=await txt('xl/styles.xml');
  if(stx){const st=P(stx);const custom={};T(st,'numFmt').forEach(f=>custom[f.getAttribute('numFmtId')]=f.getAttribute('formatCode'));
    const cx=T(st,'cellXfs')[0];
    if(cx)[...cx.children].filter(x=>x.localName==='xf').forEach((xf,i)=>{const id=+xf.getAttribute('numFmtId')||0;
      let isD=(id>=14&&id<=22)||(id>=27&&id<=36)||(id>=45&&id<=47)||(id>=50&&id<=58);
      if(!isD&&custom[id]){const c=custom[id].replace(/"[^"]*"/g,'').replace(/\[[^\]]*\]/g,'').replace(/\\./g,'');isD=/[dmyhs]/i.test(c)&&!/^general$/i.test(c);}
      dateXf[i]=isD;});}
  const colIdx=ref=>{let n=0;for(const ch of ref){const c=ch.charCodeAt(0);if(c<65||c>90)break;n=n*26+c-64;}return n-1;};
  return{sheets,async read(i){
    const x=await txt(sheets[i].path);if(!x)throw new Error('Sayfa okunamadı.');
    const doc=P(x);const out=[];
    for(const r of T(doc,'row')){
      const arr=[];
      for(const c of r.children){
        if(c.localName!=='c')continue;
        const ref=c.getAttribute('r');const ci=ref?colIdx(ref):arr.length;const t=c.getAttribute('t');
        let vEl=null;for(const ch of c.children)if(ch.localName==='v'){vEl=ch;break;}
        let v=vEl?vEl.textContent:null;
        if(t==='s')v=ss[+v];
        else if(t==='inlineStr')v=T(c,'t').map(x=>x.textContent).join('');
        else if(t==='b')v=v==='1'?'DOĞRU':'YANLIŞ';
        else if(t==='str'||t==='e'){}
        else if(v!=null&&v!==''){const num=+v;v=dateXf[+c.getAttribute('s')||0]?new Date(base+Math.round(num*86400000)):num;}
        arr[ci]=v;
      }
      for(let k=0;k<arr.length;k++)if(arr[k]===undefined)arr[k]=null;
      out.push(arr);
    }
    return out;
  }};
}


/* ============================== Veri yükleme ============================== */
function setData(name,headers,rows,width){
  const w=Math.max(width||0,headers.length);
  const seen={};
  const hs=Array.from({length:w},(_,i)=>{let h=(headers[i]??'').toString().trim()||('Alan '+(i+1));
    if(seen[h]){let k=2;while(seen[h+' ('+k+')'])k++;h=h+' ('+k+')';}seen[h]=1;return h;});
  const raw=rows.map(r=>{const a=new Array(w);for(let i=0;i<w;i++)a[i]=r[i]??null;return a;});
  S.name=name;S.raw=raw;
  S.fields=hs.map((h,i)=>({name:h,i,type:(FT[h]&&['text','number','date'].includes(FT[h]))?FT[h]:inferType(raw,i)}));
  S.data=raw.map(r=>r.map((v,i)=>conv(v,S.fields[i].type)));
  S.baseW=w;const cerr=applyCalcs();
  const ok=f=>!!fieldOf(f);
  for(const z of ['rows','cols','vals','filt'])S[z]=S[z].filter(it=>ok(it.f));
  for(const k in S.filters)if(!ok(k))delete S.filters[k];
  for(const z of ['rows','cols']) S[z].forEach(it=>{const fd=fieldOf(it.f);if(fd.type==='date'){it.grp=it.grp||'ym';}else delete it.grp;});
  S.vals.forEach(v=>{const fd=fieldOf(v.f);if(!AGG_BY_TYPE[fd.type].includes(v.agg))v.agg=defAgg(fd);});
  S.collapsed.clear();S.hidden.clear();
  closeModal();render();
  if(OPT.notify!==false)toast(`${fmtInt(raw.length)} kayıt, ${hs.length} alan yüklendi.`);
  emit('data',{name,records:raw.length,fields:S.fields.map(f=>({name:f.name,type:f.type}))});
  maybeDefaultView();
  if(cerr.length)setTimeout(()=>toast('Hesaplanan alanlarda sorun var: '+cerr.join(' · '),7000),1500);
}
const fieldOf=f=>{if(f===COUNT_F)return{name:'Kayıt Sayısı',i:-1,type:'count'};const x=S.fields.find(x=>x.name===f);if(x)return x;
  const c=S.calc.find(c=>c.level==='agg'&&c.name===f&&c.fn);return c?{name:c.name,i:-2,type:'calc',calc:c}:undefined;};
const defAgg=fd=>fd.type==='number'?'sum':fd.type==='calc'?'calc':'count';

async function loadFile(file,hasHeader=true){
  const name=file.name.replace(/\.[^.]+$/,'');const ext=(file.name.split('.').pop()||'').toLowerCase();
  busy(true);
  try{
    const buf=await file.arrayBuffer();
    if(ext==='xlsx'||ext==='xlsm'||ext==='xltx'){
      const wb=await readXlsx(buf);
      if(!wb.sheets.length)throw new Error('Çalışma kitabında sayfa yok.');
      if(wb.sheets.length===1){fromRows(name,await wb.read(0),hasHeader);}
      else{busy(false);pickSheet(name,wb,hasHeader);return;}
    }else if(ext==='xls'){throw new Error('Eski .xls biçimi desteklenmez. Dosyayı Excel\'de .xlsx veya .csv olarak kaydedip tekrar deneyin.');}
    else loadText(name,decodeText(buf),hasHeader);
  }catch(e){srcMsg(e.message||String(e),true);if($('[data-id=modal]').hidden)toast('Hata: '+(e.message||e),5000);}
  finally{busy(false);}
}
function pickSheet(name,wb,hasHeader){
  openSource('file');
  const box=$('[data-id=sheetPick]');
  box.innerHTML='<div class="fl">Bu çalışma kitabında birden fazla sayfa var — birini seçin:</div><div class="sheetlist">'+wb.sheets.map((s,i)=>`<button class="btn" data-sh="${i}">${esc(s.name)}</button>`).join('')+'</div>';
  box.onclick=async e=>{const b=e.target.closest('[data-sh]');if(!b)return;busy(true);
    try{const i=+b.dataset.sh;fromRows(name+' — '+wb.sheets[i].name,await wb.read(i),$('[data-id=hdr]').checked);}catch(er){srcMsg(er.message,true);}finally{busy(false);}};
}
async function loadApi(){
  const url=$('[data-id=apiUrl]').value.trim();if(!url){srcMsg('URL girin.',true);return;}
  const headers={};$('[data-id=apiHdr]').value.split('\n').forEach(l=>{const i=l.indexOf(':');if(i>0)headers[l.slice(0,i).trim()]=l.slice(i+1).trim();});
  const method=$('[data-id=apiMethod]').value;const opt={method,headers};
  if(method==='POST'&&$('[data-id=apiBody]').value.trim())opt.body=$('[data-id=apiBody]').value;
  srcMsg('İstek gönderiliyor…');busy(true);
  try{
    const r=await fetch(url,opt);if(!r.ok)throw new Error('Sunucu yanıtı: '+r.status+' '+r.statusText);
    const text=await r.text();
    let name;try{name=new URL(url,location.href).pathname.split('/').filter(Boolean).pop()||'API';}catch(e){name='API';}
    loadText(name,text,true,$('[data-id=apiPath]').value.trim());
    try{localStorage.setItem(KEY+'.api',JSON.stringify({url,method,h:$('[data-id=apiHdr]').value,p:$('[data-id=apiPath]').value,b:$('[data-id=apiBody]').value}));}catch(e){}
  }catch(e){srcMsg((e.message||String(e))+(e instanceof TypeError?' — Sunucuya ulaşılamadı. Sunucunun bu sayfaya CORS izni verdiğinden ve adresin doğru olduğundan emin olun.':''),true);}
  finally{busy(false);}
}
function sampleData(){
  let seed=20241;const rnd=()=>(seed=(seed*16807)%2147483647)/2147483647;
  const pick=a=>a[Math.floor(rnd()*a.length)];
  const regions={'Marmara':['İstanbul','Bursa','Kocaeli'],'İç Anadolu':['Ankara','Konya','Eskişehir'],'Ege':['İzmir','Manisa','Denizli'],'Akdeniz':['Antalya','Adana','Mersin'],'Karadeniz':['Samsun','Trabzon']};
  const rw=[['Marmara',.36],['İç Anadolu',.22],['Ege',.18],['Akdeniz',.15],['Karadeniz',.09]];
  const cats={'Elektronik':[['Dizüstü Bilgisayar',32000],['Monitör',7500],['Kulaklık',1800]],'Mobilya':[['Ofis Koltuğu',6500],['Çalışma Masası',9000],['Kitaplık',4200]],'Kırtasiye':[['Defter',85],['Kalem Seti',240],['Dosya',60]],'Ev Aletleri':[['Kahve Makinesi',5400],['Süpürge',8800]]};
  const reps=['Ayşe Yılmaz','Mehmet Kaya','Zeynep Demir','Can Öztürk','Elif Şahin','Burak Aydın'];
  const ch=['Mağaza','Online','Bayi'];
  const H=['Sipariş No','Tarih','Bölge','Şehir','Kanal','Kategori','Ürün','Satış Temsilcisi','Adet','Birim Fiyat','Tutar','Kâr'];
  const rows=[];const t0=Date.UTC(2024,0,1),days=731;
  for(let i=0;i<2600;i++){
    let d=Math.floor(rnd()*days);const dt=new Date(t0+d*864e5);const mo=dt.getUTCMonth();
    if((mo===0||mo===1)&&rnd()<.25){d=Math.floor(rnd()*days);}
    const date=new Date(t0+d*864e5);
    let x=rnd(),reg='Marmara';for(const[r,w]of rw){if(x<w){reg=r;break;}x-=w;}
    const cat=pick(Object.keys(cats));const[pr,price]=pick(cats[cat]);
    const qty=cat==='Kırtasiye'?Math.ceil(rnd()*60):Math.ceil(rnd()*(price>10000?4:9));
    const unit=Math.round(price*(0.9+rnd()*0.2)*(date.getUTCFullYear()===2025?1.38:1));
    const amt=qty*unit;const margin=cat==='Elektronik'?.12:cat==='Mobilya'?.24:cat==='Kırtasiye'?.35:.18;
    rows.push(['SP-'+(100001+i),date.toISOString().slice(0,10),reg,pick(regions[reg]),pick(ch),cat,pr,pick(reps),qty,unit,amt,Math.round(amt*(margin+(rnd()-.5)*.1))]);
  }
  rows.sort((a,b)=>a[1]<b[1]?-1:1);
  S.rows=[];S.cols=[];S.vals=[];S.filt=[];S.filters={};
  S.calc=[{name:'Maliyet',formula:'[Tutar] - [Kâr]',level:'row',type:'auto'},{name:'Kâr Marjı %',formula:'[Kâr] / [Tutar] * 100',level:'agg',type:'auto'}];
  setData('Örnek Satış Verisi',H,rows,H.length);
  S.rows=[{f:'Bölge',sort:'vdesc'},{f:'Kategori',sort:'asc'}];
  S.cols=[{f:'Tarih',grp:'y',sort:'asc'}];
  S.vals=[{f:'Tutar',agg:'sum',show:'v'}];
  S.opts.dec=0;S.collapsed.clear();
  render();
}

/* ============================== Filtreler ============================== */
const rawKey=v=>v==null?BLANK:String(v);
// Liste filtresindeki değerleri verideki anahtarlara çevirir: metin birebir, sayı ve tarih türüne göre
function listKey(fd,v){
  if(v==null||v===BLANK||(typeof v==='string'&&/^\(\s*(boş|bos)\s*\)$/i.test(v.trim())))return BLANK;
  if(fd.type==='number'){const n=typeof v==='number'?v:parseNum(String(v));return n==null?String(v):String(n);}
  if(fd.type==='date'){if(typeof v==='number')return String(v);const t=String(v).trim();if(/^-?\d{9,}$/.test(t))return t;const d=parseDate(t);return d==null?t:String(d);}
  return String(v);
}
const listKeySet=(fd,arr)=>new Set((arr||[]).map(v=>listKey(fd,v)));
function compileFilters(except){
  const fs=[];
  for(const f in S.filters){
    if(f===except)continue;const fl=S.filters[f];const fd=fieldOf(f);if(!fd)continue;const i=fd.i;
    if(fl.mode==='list'&&Array.isArray(fl.in)&&fl.in.length){const inc=listKeySet(fd,fl.in);fs.push(r=>inc.has(rawKey(r[i])));}
    else if(fl.mode==='list'&&fl.ex&&fl.ex.length){const ex=listKeySet(fd,fl.ex);fs.push(r=>!ex.has(rawKey(r[i])));}
    else if(fl.mode==='cond'){if(condActive(fl))fs.push(condPred(fd,fl));}
    else if(fl.mode==='range'){const mn=fl.min,mx=fl.max;
      if(mn!=null||mx!=null)fs.push(r=>{const v=r[i];if(v==null)return false;if(mn!=null&&v<mn)return false;if(mx!=null&&v>mx)return false;return true;});}
  }
  if(!fs.length)return()=>true;
  return r=>{for(const f of fs)if(!f(r))return false;return true;};
}
const condActive=fl=>!!fl&&(fl.op==='blank'||fl.op==='notblank'||((fl.op==='in'||fl.op==='notin')?(fl.vals||[]).length>0:fl.op==='between'?(String(fl.v??'')!==''||String(fl.v2??'')!==''):String(fl.v??'')!==''));
const filterActive=f=>{const fl=S.filters[f];return !!fl&&((fl.mode==='list'&&Array.isArray(fl.in)&&fl.in.length>0)||(fl.mode==='list'&&!Array.isArray(fl.in)&&fl.ex&&fl.ex.length>0)||(fl.mode==='range'&&(fl.min!=null||fl.max!=null))||(fl.mode==='cond'&&condActive(fl)));};
const COND_OPS={in:{l:'IN — listedeki değerlerden biri',s:'IN'},notin:{l:'NOT IN — listedeki değerler dışında',s:'NOT IN'},eq:{l:'= Eşittir',s:'='},ne:{l:'≠ Eşit değil',s:'≠'},
  contains:{l:'İçerir',s:'içerir'},notcontains:{l:'İçermez',s:'içermez'},starts:{l:'İle başlar',s:'ile başlar'},ends:{l:'İle biter',s:'ile biter'},
  gt:{l:'> Büyüktür',s:'>'},gte:{l:'≥ Büyük veya eşit',s:'≥'},lt:{l:'< Küçüktür',s:'<'},lte:{l:'≤ Küçük veya eşit',s:'≤'},between:{l:'Arasında (sınırlar dahil)',s:'arasında'},
  blank:{l:'Boş',s:'boş'},notblank:{l:'Boş değil',s:'boş değil'}};
const OPS_BY_TYPE={text:['in','notin','eq','ne','contains','notcontains','starts','ends','blank','notblank'],
  number:['in','notin','eq','ne','gt','gte','lt','lte','between','blank','notblank'],date:['in','notin','eq','ne','gt','gte','lt','lte','between','blank','notblank']};
function condNorm(type){
  if(type==='number')return x=>{if(typeof x==='number')return x;const t=String(x).trim();
    if(/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(t))return parseFloat(t.replace(/\./g,'').replace(',','.'));return parseNum(t);};
  if(type==='date')return x=>{const t=typeof x==='number'?x:parseDate(String(x).trim());return t==null?null:Math.floor(t/864e5);};
  return x=>x==null?null:String(x).trim().toLocaleLowerCase('tr');
}
const isBlankTok=v=>/^\(?\s*(boş|bos|null|blank|empty)\s*\)?$/i.test(String(v).trim());
function parseInList(text){
  let t=String(text??'').trim();if(/^\([\s\S]*\)$/.test(t))t=t.slice(1,-1);
  const parts=/[\n\r\t;]/.test(t)?t.split(/[\n\r\t;]+/):t.split(',');
  const out=[],seen=new Set();
  for(let x of parts){x=x.trim();if(x.length>1&&((x[0]==="'"&&x.endsWith("'"))||(x[0]==='"'&&x.endsWith('"'))))x=x.slice(1,-1).trim();if(x===''||seen.has(x))continue;seen.add(x);out.push(x);}
  return out;
}
function condPred(fd,fl){
  const i=fd.i,op=fl.op,nz=condNorm(fd.type);
  if(op==='blank')return r=>r[i]==null;
  if(op==='notblank')return r=>r[i]!=null;
  if(op==='in'||op==='notin'||op==='eq'||op==='ne'){
    const list=(op==='in'||op==='notin')?(fl.vals||[]):[fl.v];let blank=false;const set=new Set();
    for(const v of list){if(v==null)continue;if(isBlankTok(v)){blank=true;continue;}const k=nz(v);if(k!=null)set.add(k);}
    const pos=op==='in'||op==='eq';
    return r=>{const x=r[i];const hit=x==null?blank:set.has(nz(x));return pos?hit:!hit;};
  }
  if(op==='contains'||op==='notcontains'||op==='starts'||op==='ends'){
    const q=String(fl.v??'').toLocaleLowerCase('tr'),neg=op==='notcontains';
    return r=>{const x=r[i];if(x==null)return neg;const t=(fd.type==='date'?fmtDate(x):String(x)).toLocaleLowerCase('tr');
      const h=op==='starts'?t.startsWith(q):op==='ends'?t.endsWith(q):t.includes(q);return neg?!h:h;};
  }
  const a=String(fl.v??'')===''?null:nz(fl.v),b=op==='between'&&String(fl.v2??'')!==''?nz(fl.v2):null;
  return r=>{const x=r[i];if(x==null)return false;const k=nz(x);if(k==null)return false;
    switch(op){case 'gt':return a==null||k>a;case 'gte':return a==null||k>=a;case 'lt':return a==null||k<a;case 'lte':return a==null||k<=a;case 'between':return(a==null||k>=a)&&(b==null||k<=b);}return true;};
}
function filterDesc(f){
  const fl=S.filters[f],fd=fieldOf(f);if(!fl||!fd)return '';
  const dv=v=>{if(fd.type==='date'){const t=parseDate(String(v));return t==null?String(v):fmtDate(t,false);}return String(v);};
  if(fl.mode==='list'&&Array.isArray(fl.in)){const v=fl.in.map(x=>{const k=listKey(fd,x);return k===BLANK?'(Boş)':fd.type==='date'&&/^-?\d+$/.test(k)?fmtDate(+k,false):String(x);});
    return 'IN ('+v.slice(0,3).join(', ')+(v.length>3?', +'+(v.length-3):'')+')';}
  if(fl.mode==='list')return fmtInt(fl.ex.length)+' değer hariç';
  if(fl.mode==='range'){const fv=v=>fd.type==='date'?fmtDate(v,false):nf(0,4).format(v);return fl.min!=null&&fl.max!=null?fv(fl.min)+' – '+fv(fl.max):fl.min!=null?'≥ '+fv(fl.min):'≤ '+fv(fl.max);}
  const o=COND_OPS[fl.op];if(!o)return '';
  if(fl.op==='in'||fl.op==='notin'){const v=fl.vals||[];return o.s+' ('+v.slice(0,3).map(dv).join(', ')+(v.length>3?', +'+(v.length-3):'')+')';}
  if(fl.op==='between')return (String(fl.v??'')!==''?dv(fl.v):'…')+' – '+(String(fl.v2??'')!==''?dv(fl.v2):'…');
  if(fl.op==='blank'||fl.op==='notblank')return o.s;
  return o.s+' '+(['contains','notcontains','starts','ends'].includes(fl.op)?'"'+fl.v+'"':dv(fl.v));
}

/* ============================== Pivot motoru ============================== */
function dimKey(it,row){
  const v=row[it.fd.i];if(v==null)return BLANK;
  if(it.fd.type==='date'){const d=new Date(v),y=d.getUTCFullYear(),mo=d.getUTCMonth()+1;
    switch(it.grp||'ym'){case 'y':return ''+y;case 'q':return y+'-Q'+Math.ceil(mo/3);case 'm':return pad(mo);
      case 'd':return y+'-'+pad(mo)+'-'+pad(d.getUTCDate());case 'wd':return ''+((d.getUTCDay()+6)%7+1);default:return y+'-'+pad(mo);}}
  return typeof v==='number'?String(v):v;
}
function labelOf(it,k){
  if(k===BLANK)return '(Boş)';
  if(it.fd.type==='date'){
    switch(it.grp||'ym'){case 'y':return k;case 'q':return k.replace('-Q',' Ç');case 'm':return MONTHS[+k-1];
      case 'd':{const[y,m,d]=k.split('-');return d+'.'+m+'.'+y;}case 'wd':return DAYS[+k-1];
      default:{const[y,m]=k.split('-');return MON3[+m-1]+' '+y;}}}
  if(it.fd.type==='number')return nf(0,4).format(+k);
  return k;
}
function cmpKey(a,b){
  if(a===b)return 0;if(a===BLANK)return 1;if(b===BLANK)return -1;
  const na=+a,nb=+b;if(a!==''&&b!==''&&!isNaN(na)&&!isNaN(nb))return na-nb;
  return coll.compare(a,b);
}
function aggVal(A,agg){
  if(agg==='calc'){let r;try{r=A.fn(A);}catch(e){r=null;}return typeof r==='number'&&isFinite(r)?r:null;}
  switch(agg){case 'sum':return A.c?A.s:null;case 'count':return A.c;case 'avg':return A.c?A.s/A.c:null;
    case 'min':return A.c?A.mn:null;case 'max':return A.c?A.mx:null;case 'distinct':return A.set.size;}
  return null;
}
function valName(v){
  if(v.f===COUNT_F)return 'Kayıt Sayısı'+(v.show!=='v'?' ('+SHOW[v.show]+')':'');
  if(v.agg==='calc')return v.f+(v.show&&v.show!=='v'?' ('+SHOW[v.show]+')':'');
  return AGG[v.agg]+': '+v.f+(v.show&&v.show!=='v'?' ('+SHOW[v.show]+')':'');
}
function compute(){
  const t0=performance.now();
  const rowsI=S.rows.map(it=>({...it,fd:fieldOf(it.f)})).filter(x=>x.fd);
  const colsI=S.cols.map(it=>({...it,fd:fieldOf(it.f)})).filter(x=>x.fd);
  let vals=S.vals.map(v=>({...v,show:v.show||'v',fd:fieldOf(v.f)})).filter(x=>x.fd);
  const implicit=!vals.length;
  if(implicit)vals=[{f:COUNT_F,agg:'count',show:'v',fd:fieldOf(COUNT_F)}];
  const nv=vals.length,hasC=colsI.length>0;
  const filt=compileFilters();
  const cells=new Map(),colMap=new Map();
  const root={key:'',parts:[],ch:new Map(),lvl:0,id:'0|'};
  const newA=()=>vals.map(v=>({s:0,c:0,mn:Infinity,mx:-Infinity,set:v.agg==='distinct'?new Set():null,
    dep:v.agg==='calc'?new Float64Array(v.fd.calc.deps.length):null,fn:v.agg==='calc'?v.fd.calc.fn:null}));
  const upd=(key,row)=>{
    let a=cells.get(key);if(!a){a=newA();cells.set(key,a);}
    for(let j=0;j<nv;j++){const v=vals[j],A=a[j];
      if(v.agg==='calc'){A.c++;const D=v.fd.calc.deps;for(let k=0;k<D.length;k++){const di=D[k];if(di>=0){const x=row[di];if(typeof x==='number')A.dep[k]+=x;}}continue;}
      if(v.f===COUNT_F){A.c++;continue;}
      const x=row[v.fd.i];if(x==null)continue;A.c++;
      if(typeof x==='number'){A.s+=x;if(x<A.mn)A.mn=x;if(x>A.mx)A.mx=x;}
      if(A.set)A.set.add(x);}
  };
  let nRec=0;const nR=rowsI.length;
  for(const row of S.data){
    if(!filt(row))continue;nRec++;
    let ck='';if(hasC){const cp=colsI.map(it=>dimKey(it,row));ck=cp.join(SEP);if(!colMap.has(ck))colMap.set(ck,cp);}
    else if(!colMap.has(''))colMap.set('',[]);
    let node=root;
    upd('0|\x1d'+ck,row);if(hasC)upd('0|\x1d'+TOTAL,row);
    for(let l=0;l<nR;l++){
      const k=dimKey(rowsI[l],row);let c=node.ch.get(k);
      if(!c){const parts=node.parts.concat([k]);c={key:k,parts,ch:new Map(),lvl:l+1,id:(l+1)+'|'+parts.join(SEP)};node.ch.set(k,c);}
      node=c;upd(node.id+'\x1d'+ck,row);if(hasC)upd(node.id+'\x1d'+TOTAL,row);
    }
  }
  const totCk=hasC?TOTAL:'';
  const rawV=(rid,ck,j)=>{const a=cells.get(rid+'\x1d'+ck);return a?aggVal(a[j],vals[j].agg):null;};
  // sıralama
  const sortKids=node=>{
    const it=rowsI[node.lvl];const arr=[...node.ch.values()];const so=it.sort||'asc';
    if(so==='vdesc'||so==='vasc'){const sg=so==='vdesc'?-1:1;arr.sort((a,b)=>{const x=rawV(a.id,totCk,0),y=rawV(b.id,totCk,0);
      if(x==null&&y==null)return cmpKey(a.key,b.key);if(x==null)return 1;if(y==null)return -1;return sg*(x-y)||cmpKey(a.key,b.key);});}
    else{const sg=so==='desc'?-1:1;arr.sort((a,b)=>sg*cmpKey(a.key,b.key));}
    return arr;
  };
  let colKeys=[...colMap.values()];
  if(hasC){
    colKeys.sort((a,b)=>{
      for(let l=0;l<colsI.length;l++){const so=colsI[l].sort||'asc';
        if(a[l]===b[l])continue;
        if((so==='vdesc'||so==='vasc')&&colsI.length===1){const x=rawV('0|',a.join(SEP),0)??-Infinity,y=rawV('0|',b.join(SEP),0)??-Infinity;return (so==='vdesc'?-1:1)*(x-y)||cmpKey(a[l],b[l]);}
        return (so==='desc'?-1:1)*cmpKey(a[l],b[l]);}
      return 0;});
  }
  let colNote='';
  if(colKeys.length>250){colNote=`Sütun sayısı çok fazla (${fmtInt(colKeys.length)}); ilk 250 sütun gösteriliyor.`;colKeys=colKeys.slice(0,250);}
  const running=new Map();
  const val=(rid,ck,j)=>{
    const x=rawV(rid,ck,j),sh=vals[j].show;
    if(x==null||sh==='v'||(vals[j].fd.type==='date'&&(vals[j].agg==='min'||vals[j].agg==='max')&&(sh==='rr'||sh==='rc')))return x;
    if(sh==='rr'&&nR&&rid!=='0|'){
      const key='r'+j+'\x1d'+ck;
      if(!running.has(key)){
        const out=new Map();
        const visit=node=>{let sum=0;for(const child of sortKids(node)){const v=rawV(child.id,ck,j);if(v!=null){sum+=v;out.set(child.id,sum);}if(child.ch.size)visit(child);}};
        visit(root);running.set(key,out);
      }
      return running.get(key).get(rid)??null;
    }
    if(sh==='rc'&&hasC&&ck!==TOTAL){
      const key='c'+j+'\x1d'+rid;
      if(!running.has(key)){
        const out=new Map();let prefix=null,sum=0;
        for(const parts of colKeys){const p=parts.slice(0,-1).join(SEP),k=parts.join(SEP);if(p!==prefix){prefix=p;sum=0;}const v=rawV(rid,k,j);if(v!=null){sum+=v;out.set(k,sum);}}
        running.set(key,out);
      }
      return running.get(key).get(ck)??null;
    }
    if(!isPct(vals[j]))return x;
    const den=sh==='pg'?rawV('0|',totCk,j):sh==='pr'?rawV(rid,totCk,j):rawV('0|',ck,j);
    return den?x/den:null;
  };
  const runningKeys=(parts,axis)=>{
    if(!parts.length)return null;
    if(axis==='rr'){
      let node=root;for(const k of parts.slice(0,-1)){node=node.ch.get(k);if(!node)return null;}
      const keys=[];for(const child of sortKids(node)){keys.push(child.key);if(child.key===parts[parts.length-1])break;}return new Set(keys);
    }
    const prefix=parts.slice(0,-1).join(SEP),keys=[];
    for(const p of colKeys){if(p.slice(0,-1).join(SEP)!==prefix)continue;keys.push(p[p.length-1]);if(p.join(SEP)===parts.join(SEP))break;}return new Set(keys);
  };
  // satır yerleşimi
  const body=[];const dataRows=[];const tgIds=[];
  const build=node=>{
    const l=node.lvl,lab=esc(labelOf(rowsI[l-1],node.key));
    if(l===nR){const r={cells:[`<th class="rl">${lab}</th>`],rid:node.id,parts:node.parts,kind:'leaf'};dataRows.push(r);return[r];}
    if(S.collapsed.has(node.id)){const r={cells:[`<th class="rl grp" colspan="${nR-l+1}"><span class="tg" data-tg="${tgIds.push(node.id)-1}">▸</span>${lab}</th>`],rid:node.id,parts:node.parts,kind:'col',nid:node.id};dataRows.push(r);return[r];}
    let out=[];for(const c of sortKids(node))out.push(...build(c));
    if(S.opts.sub)out.push({cells:[`<th class="rl" colspan="${nR-l}">Toplam</th>`],rid:node.id,parts:node.parts,kind:'sub'});
    out[0].cells.unshift(`<th class="rl grp" rowspan="${out.length}"><span class="tg" data-tg="${tgIds.push(node.id)-1}">▾</span>${lab}</th>`);
    return out;
  };
  if(nR){for(const c of sortKids(root))body.push(...build(c));}
  else if(nRec||hasC){const r={cells:[`<th class="rl">Toplam</th>`],rid:'0|',parts:[],kind:'leaf'};body.push(r);dataRows.push(r);}
  return{tgIds,rowsI,colsI,vals,implicit,nv,hasC,cells,root,colKeys,colNote,body,dataRows,val,rawV,runningKeys,totCk,nRec,ms:performance.now()-t0,valName:j=>valName(vals[j])};
}
function fmtVal(x,v){
  if(x==null||(typeof x==='number'&&!isFinite(x)))return '';
  if(isPct(v))return pctF.format(x);
  if(v.fd&&v.fd.type==='date'&&(v.agg==='min'||v.agg==='max'))return fmtDate(x);
  if(v.agg==='count'||v.agg==='distinct')return fmtInt(x);
  return nf(S.opts.dec,S.opts.dec).format(x);
}

/* ============================== Tablo ============================== */
function tableHTML(P,limit=3000){
  const nR=P.rowsI.length,nRL=Math.max(nR,1),nv=P.nv,hasC=P.hasC;
  const cks=hasC?P.colKeys.map(p=>p.join(SEP)):[''];
  const vcols=[];cks.forEach((ck,ci)=>P.vals.forEach((v,j)=>vcols.push({ck,j,ci})));
  if(hasC&&S.opts.tot)P.vals.forEach((v,j)=>vcols.push({ck:TOTAL,j,tot:true}));
  const L=hasC?P.colsI.length:0,V=(nv>1||!hasC)?1:0,hr=L+V;
  let h='<thead>';
  const rowDimCells=()=>nR?P.rowsI.map(it=>`<th class="rh">${esc(it.f)}${it.fd.type==='date'?' <small style="color:var(--faint);font-weight:400">('+GRP[it.grp||'ym']+')</small>':''}</th>`).join(''):`<th class="rh"></th>`;
  for(let l=0;l<L;l++){
    h+='<tr>';
    if(l===0&&hr>1)h+=`<th class="rh" colspan="${nRL}" rowspan="${hr-1}" style="vertical-align:bottom;color:var(--muted);font-weight:500">${P.colsI.map(c=>esc(c.f)).join(' › ')}</th>`;
    if(l===hr-1)h+=rowDimCells();
    let i=0;
    while(i<P.colKeys.length){
      const pre=P.colKeys[i].slice(0,l+1).join(SEP);let k=i;while(k<P.colKeys.length&&P.colKeys[k].slice(0,l+1).join(SEP)===pre)k++;
      h+=`<th colspan="${(k-i)*nv}">${esc(labelOf(P.colsI[l],P.colKeys[i][l]))}</th>`;i=k;
    }
    if(l===0&&S.opts.tot)h+=`<th class="tc" colspan="${nv}" rowspan="${L}">Toplam</th>`;
    h+='</tr>';
  }
  if(V){
    h+='<tr>'+rowDimCells();
    vcols.forEach(c=>{h+=`<th class="vh${c.tot?' tc':''}">${esc(P.valName(c.j))}</th>`;});
    h+='</tr>';
  }
  h+='</thead><tbody>';
  // ısı haritası aralığı
  let heat=null;
  if(S.opts.heat){heat=P.vals.map(()=>({mn:Infinity,mx:-Infinity}));
    for(const r of P.dataRows)for(const c of vcols){if(c.tot)continue;const x=P.val(r.rid,c.ck,c.j);if(x!=null&&isFinite(x)){const H=heat[c.j];if(x<H.mn)H.mn=x;if(x>H.mx)H.mx=x;}}}
  const rows=P.body.slice();
  if(nR&&S.opts.tot&&P.nRec)rows.push({cells:[`<th class="rl" colspan="${nR}">Genel Toplam</th>`],rid:'0|',parts:[],kind:'gt'});
  const meta=[];let truncated=false;const cfx=cfPrepare(P,rows,vcols);
  rows.forEach((r,ri)=>{
    if(ri>=limit){truncated=true;return;}
    meta[ri]=r;
    let cl=r.kind==='sub'?'sub':r.kind==='gt'?'gt':'';
    const cells=r.cells.join('');
    h+=`<tr class="${cl}">${cells}`;
    vcols.forEach((c,ci)=>{
      const x=P.val(r.rid,c.ck,c.j);const v=P.vals[c.j];let st='';
      if(heat&&!c.tot&&(r.kind==='leaf'||r.kind==='col')&&x!=null){const H=heat[c.j];const t=H.mx>H.mn?(x-H.mn)/(H.mx-H.mn):1;st=` style="background:rgba(${CH().heat},${(0.06+t*0.5).toFixed(3)})"`;}
      const dv=x==null?'':(isPct(v)?x*100:x);let inner=fmtVal(x,v);
      const fx=cfx?cfx(r,c,ci,x):null;
      if(fx){const cs=cfCellStyle(fx);if(cs)st=` style="${cs}"`;if(fx.hide)inner='<span class="cfh">'+inner+'</span>';if(fx.icon)inner=`<span class="cfi" style="color:${fx.icon.color}">${fx.icon.ch}</span>`+inner;}
      h+=`<td class="${c.tot?'tc':''}${x<0&&!(fx&&fx.fg)?' neg':''}" data-r="${ri}" data-c="${ci}" data-v="${dv}"${st}>${inner}</td>`;
    });
    h+='</tr>';
  });
  h+='</tbody>';
  return{html:`<table class="pt">${h}</table>`,meta,vcols,truncated,total:rows.length};
}
function renderTable(P,out){
  const T=tableHTML(P);LASTP={P,T};
  let notes='';
  if(P.implicit&&(P.rowsI.length||P.colsI.length))notes+=`<div class="note">Değerler alanı boş olduğu için kayıt sayısı gösteriliyor. Bir sayı alanını <b>Değerler</b>'e sürükleyerek toplam, ortalama vb. alabilirsiniz.</div>`;
  if(P.colNote)notes+=`<div class="note">${P.colNote}</div>`;
  if(T.truncated)notes+=`<div class="note">Tabloda ilk 3.000 satır gösteriliyor (toplam ${fmtInt(T.total)}). Tamamı için Excel'e aktarın veya grupları daraltın.</div>`;
  out.innerHTML=`<div class="ptw">${T.html}</div>${notes}<div class="note" style="color:var(--faint)">İpucu: Bir hücreye tıklayarak o değeri oluşturan kayıtları görebilirsiniz. ▾ / ▸ ile grupları daraltıp genişletin.</div>`;
}

/* ============================== Grafik ============================== */
function chartData(P){
  const C=CH();const nR=P.rowsI.length;let cats,series=[],note='';
  if(!nR&&P.hasC){
    cats=P.colKeys.map(p=>({label:p.map((k,l)=>labelOf(P.colsI[l],k)).join(' · '),ck:p.join(SEP),parts:p,src:'cols'}));
    series=P.vals.map((v,j)=>({name:P.valName(j),j,v,data:null}));
    if(cats.length>S.opts.max){note=`İlk ${S.opts.max} kategori gösteriliyor (toplam ${cats.length}).`;cats=cats.slice(0,S.opts.max);}
    series.forEach(s=>s.data=cats.map(c=>P.val('0|',c.ck,s.j)));
  }else{
    cats=nR?P.dataRows.map(r=>({label:r.parts.map((k,l)=>labelOf(P.rowsI[l],k)).join(' · '),rid:r.rid,parts:r.parts,src:'rows'})):[{label:'Toplam',rid:'0|',parts:null}];
    if(cats.length>S.opts.max){note=`İlk ${S.opts.max} kategori gösteriliyor (toplam ${fmtInt(cats.length)}). Sınırı araç çubuğundan değiştirebilir veya grupları daraltabilirsiniz.`;cats=cats.slice(0,S.opts.max);}
    const cks=P.hasC?P.colKeys:[[]];
    cks.forEach(parts=>{const ck=parts.join(SEP);P.vals.forEach((v,j)=>{const nm=[];
      if(P.hasC)nm.push(parts.map((k,l)=>labelOf(P.colsI[l],k)).join(' · '));
      if(P.nv>1||!P.hasC)nm.push(P.valName(j));
      series.push({name:nm.join(' · '),ck,j,v});});});
    series.forEach(s=>s.data=cats.map(c=>P.val(c.rid,s.ck,s.j)));
  }
  if(series.length>8){note+=(note?' ':'')+`İlk 8 seri gösteriliyor (toplam ${series.length}). Sütun alanını filtreleyerek daraltabilirsiniz.`;series=series.slice(0,8);}
  series.forEach((s,i)=>s.color=C.pal[i]);
  const title=P.vals.map(v=>valName(v)).join(', ')+(nR?' — '+P.rowsI.map(r=>r.f).join(' / '):'')+(P.hasC?' × '+P.colsI.map(c=>c.f).join(' / '):'');
  return{cats,series,note,title};
}
function niceTicks(lo,hi,n){
  const span=hi-lo||1;const s0=span/n;const mag=10**Math.floor(Math.log10(s0));const r=s0/mag;
  const step=(r<=1?1:r<=2?2:r<=2.5?2.5:r<=5?5:10)*mag;
  const a=Math.floor(lo/step+1e-9)*step,b=Math.ceil(hi/step-1e-9)*step;const t=[];
  for(let v=a;v<=b+step*1e-6;v+=step)t.push(+v.toPrecision(12));
  return t;
}
function vbar(x,w,yb,yv,r){const h=Math.abs(yb-yv);if(h<0.5)return '';r=Math.min(r,w/2,h);
  if(yv<yb)return `M${x},${yb}V${yv+r}Q${x},${yv} ${x+r},${yv}H${x+w-r}Q${x+w},${yv} ${x+w},${yv+r}V${yb}Z`;
  return `M${x},${yb}V${yv-r}Q${x},${yv} ${x+r},${yv}H${x+w-r}Q${x+w},${yv} ${x+w},${yv-r}V${yb}Z`;}
function hbarP(y,h,xb,xv,r){const w=Math.abs(xv-xb);if(w<0.5)return '';r=Math.min(r,h/2,w);
  if(xv>xb)return `M${xb},${y}H${xv-r}Q${xv},${y} ${xv},${y+r}V${y+h-r}Q${xv},${y+h} ${xv-r},${y+h}H${xb}Z`;
  return `M${xb},${y}H${xv+r}Q${xv},${y} ${xv},${y+r}V${y+h-r}Q${xv},${y+h} ${xv+r},${y+h}H${xb}Z`;}
function legend(items,W,x0,y0,toggle){
  const C=CH();
  let x=x0,y=0,svg='';const rowH=20;
  items.forEach(s=>{const label=trunc(s.name,42);const w=26+label.length*6.6+14;
    if(x+w>W&&x>x0){x=x0;y+=rowH;}
    const off=toggle&&S.hidden.has(s.name);
    svg+=`<g ${toggle?`class="lg" data-s="${esc(s.name)}" style="cursor:pointer"`:''} transform="translate(${x},${y0+y})" opacity="${off?0.35:1}"><title>${esc(s.name)}</title><rect width="12" height="12" rx="3" y="2" fill="${s.color}"/><text x="18" y="12.5" font-size="12" fill="${C.label}">${esc(label)}</text></g>`;
    x+=w;});
  return{svg,h:items.length?y+rowH+6:0};
}
const tipRow=(c,n,v)=>`<div class="r"><i style="background:${c}"></i><span>${esc(n)}</span><em>${v}</em></div>`;
const PALS={okyanus:['#1f77b4','#2ec4b6','#0b4f8a','#7fb8e0','#0f8b8d','#164e63','#5aa9a5','#3a9bd5'],
  gunbatimi:['#d1495b','#edae49','#00798c','#30638e','#003d5b','#f28f3b','#7a9e7e','#9c6644'],
  kurumsal:['#1f4e8c','#c7a446','#5fa0dc','#2f7d6d','#12284a','#9b4d5c','#8aa4c8','#5b6b84'],
  toprak:['#7c5c3b','#3e6b48','#c9a66b','#a65d3f','#6b8f71','#d4a373','#4f5d75','#b08968']};
const PAL_NAMES={tema:'Tema (varsayılan)',okyanus:'Okyanus',gunbatimi:'Gün batımı',kurumsal:'Kurumsal',toprak:'Toprak',tek:'Tek renk tonları'};
function mixHex(hex,t,to){const p=h=>[1,3,5].map(i=>parseInt(h.slice(i,i+2),16));const a=p(hex),b=p(to||'#ffffff');return '#'+a.map((v,i)=>Math.round(v+(b[i]-v)*t).toString(16).padStart(2,'0')).join('');}
function palette(D){const C=CH();const k=(D&&D.palette)||'tema';
  if(k==='tek'){const c=/^#[0-9a-f]{6}$/i.test((D&&D.color)||'')?D.color:C.pal[0];const bg=/^#[0-9a-f]{6}$/i.test(C.bg)?C.bg:'#ffffff';return[0,.3,.5,.65,.78,.15,.42,.58].map((t,i)=>i===0?c:mixHex(c,t,i>=5?'#000000':bg));}
  const pl=PALS[k]||C.pal;return THEME==='koyu'&&PALS[k]?pl.map(c=>mixHex(c,.3,'#ffffff')):pl;}
function mkFmt(D){D=D||{};const dec=D.dec!=null&&D.dec!==''?+D.dec:null,pre=D.prefix||'',suf=D.suffix||'';
  const num=(v,d)=>nf(d,d).format(v);
  return{
    val:(v,s)=>{if(v==null||!isFinite(v))return '';const sv=s&&s.v;if(sv&&isPct(sv))return pctF.format(v);if(sv&&sv.fd&&sv.fd.type==='date'&&(sv.agg==='min'||sv.agg==='max'))return fmtDate(v);
      return pre+(dec!=null?num(v,dec):fmtVal(v,sv||{agg:'sum'}))+suf;},
    axis:(v,pct)=>pct?pct0.format(v):pre+(D.compact===false?num(v,dec??0):cmpF.format(v))+suf,
    short:(v,pct)=>pct?pctF.format(v):pre+(D.compact===false?num(v,dec??S.opts.dec):cmpF.format(v))+suf};}
function linePath(pts,smooth){
  if(!smooth||pts.length<3)return 'M'+pts.map(p=>p[0].toFixed(1)+','+p[1].toFixed(1)).join('L');
  let d='M'+pts[0][0].toFixed(1)+','+pts[0][1].toFixed(1);
  for(let i=0;i<pts.length-1;i++){const p0=pts[i-1]||pts[i],p1=pts[i],p2=pts[i+1],p3=pts[i+2]||p2;
    d+=`C${(p1[0]+(p2[0]-p0[0])/6).toFixed(1)},${(p1[1]+(p2[1]-p0[1])/6).toFixed(1)} ${(p2[0]-(p3[0]-p1[0])/6).toFixed(1)},${(p2[1]-(p3[1]-p1[1])/6).toFixed(1)} ${p2[0].toFixed(1)},${p2[1].toFixed(1)}`;}
  return d;}
function squarify(items,x,y,w,h){
  const tot=items.reduce((a,b)=>a+b.v,0);if(!tot||w<=0||h<=0)return[];const sc=w*h/tot;const nodes=items.map(d=>({d,a:d.v*sc}));const out=[];let row=[],rx=x,ry=y,rw=w,rh=h;
  const worst=(r,len)=>{const s=r.reduce((a,b)=>a+b.a,0);let mx=0,mn=Infinity;for(const q of r){if(q.a>mx)mx=q.a;if(q.a<mn)mn=q.a;}return Math.max(len*len*mx/(s*s),(s*s)/(len*len*mn));};
  const lay=r=>{const s=r.reduce((a,b)=>a+b.a,0);
    if(rw>=rh){const cw=s/rh;let yy=ry;for(const q of r){const hh=q.a/cw;out.push({d:q.d,x:rx,y:yy,w:cw,h:hh});yy+=hh;}rx+=cw;rw-=cw;}
    else{const ch=s/rw;let xx=rx;for(const q of r){const ww=q.a/ch;out.push({d:q.d,x:xx,y:ry,w:ww,h:ch});xx+=ww;}ry+=ch;rh-=ch;}};
  let i=0;while(i<nodes.length){const n=nodes[i],len=Math.min(rw,rh);if(!row.length||worst([...row,n],len)<=worst(row,len)){row.push(n);i++;}else{lay(row);row=[];}}
  if(row.length)lay(row);return out;}
/* drawChart(cd, W, o): o = { H: sabit yükseklik, D: tasarım, chart: tür, hidden: Set, noTitle, sel: seçili kategori } */
function drawChart(cd,W,o){
  o=o||{};const D=o.D||S.design||{};const C=CH();const tips=[];const type=o.chart||S.chart;const hidden=o.hidden||S.hidden;
  const pal=palette(D);cd.series.forEach((s,i)=>s.color=pal[i%pal.length]);
  const F=mkFmt(D);const sel=o.sel;const dim=i=>sel!=null&&sel!==i?' opacity=".28"':'';
  let titleH=0,head='';
  if(!o.noTitle&&D.showTitle!==false){const title=D.title||cd.title;head=`<text x="4" y="17" font-size="14" font-weight="700" fill="${C.text}">${esc(trunc(title,Math.floor(W/7.5)))}</text>`;titleH=26;
    if(D.subtitle){head+=`<text x="4" y="35" font-size="12" fill="${C.axis}">${esc(trunc(D.subtitle,Math.floor(W/6.4)))}</text>`;titleH=44;}}
  else if(!o.noTitle&&D.subtitle){head=`<text x="4" y="14" font-size="12" fill="${C.axis}">${esc(D.subtitle)}</text>`;titleH=22;}
  const legPos=D.legend||'top';
  const legs=(items,toggle)=>{if(legPos==='none'||!items.length)return{top:{svg:'',h:0},bot:{svg:'',h:0}};
    if(legPos==='bottom')return{top:{svg:'',h:0},bot:legend(items,W-8,4,0,toggle)};return{top:legend(items,W-8,4,titleH+4,toggle),bot:{svg:'',h:0}};};
  const wrap=(H,body,L)=>`<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" font-family="Segoe UI, Roboto, Arial, sans-serif"><rect width="100%" height="100%" fill="${C.bg}"/>${head}${L.top.svg}${L.bot.h?`<g transform="translate(0,${H-L.bot.h})">${L.bot.svg}</g>`:''}${body}</svg>`;
  const first=cd.series.find(x=>!hidden.has(x.name))||cd.series[0];
  const empty=(H,msg)=>({svg:wrap(H,`<text x="${W/2}" y="${H/2}" text-anchor="middle" fill="${C.faint}" font-size="12.5">${esc(msg)}</text>`,{top:{svg:'',h:0},bot:{svg:'',h:0}}),tips,note:''});
  if(!cd.series.length||!cd.cats.length)return empty(o.H||300,'Gösterilecek veri yok');
  let svg='';
  /* ---------- pasta / halka ---------- */
  if(type==='pie'||type==='donut'){
    const s=first;
    let items=cd.cats.map((c,i)=>({name:c.label,v:s.data[i],ci:i})).filter(d=>d.v!=null&&d.v>0);
    const negs=cd.cats.length-items.length;
    if(items.length>8){items.sort((a,b)=>b.v-a.v);const rest=items.slice(7);items=items.slice(0,7);items.push({name:`Diğer (${rest.length})`,v:rest.reduce((a,b)=>a+b.v,0),other:true});}
    items.forEach((d,i)=>d.color=d.other?C.other:pal[i%pal.length]);
    const tot=items.reduce((a,b)=>a+b.v,0);const L=legs(items,false);
    const H=o.H||Math.max(380,Math.min(560,W*0.55))+L.top.h;
    const avail=H-titleH-L.top.h-L.bot.h;const cy=titleH+L.top.h+avail/2,cx=W/2;
    const R=Math.max(24,Math.min(W/2-(W<360?40:80),avail/2-(avail<220?16:26)));const r0=type==='donut'?R*0.6:0;
    let a=-Math.PI/2;
    if(!items.length)svg+=`<text x="${cx}" y="${cy}" text-anchor="middle" fill="${C.faint}">Gösterilecek pozitif değer yok</text>`;
    items.forEach(d=>{
      const ang=d.v/tot*Math.PI*2,a1=a+ang;const p=(r,t)=>[cx+r*Math.cos(t),cy+r*Math.sin(t)];let path;
      if(items.length===1){path=`M${cx-R},${cy}A${R},${R} 0 1 1 ${cx+R},${cy}A${R},${R} 0 1 1 ${cx-R},${cy}Z`+(r0?`M${cx-r0},${cy}A${r0},${r0} 0 1 0 ${cx+r0},${cy}A${r0},${r0} 0 1 0 ${cx-r0},${cy}Z`:'');}
      else{const lg1=ang>Math.PI?1:0;const[x1,y1]=p(R,a),[x2,y2]=p(R,a1);
        if(r0){const[x3,y3]=p(r0,a1),[x4,y4]=p(r0,a);path=`M${x1},${y1}A${R},${R} 0 ${lg1} 1 ${x2},${y2}L${x3},${y3}A${r0},${r0} 0 ${lg1} 0 ${x4},${y4}Z`;}
        else path=`M${cx},${cy}L${x1},${y1}A${R},${R} 0 ${lg1} 1 ${x2},${y2}Z`;}
      tips.push(`<b>${esc(d.name)}</b>`+tipRow(d.color,s.name,F.val(d.v,s))+tipRow('transparent','Pay',pctF.format(d.v/tot)));
      svg+=`<path class="mk" d="${path}" fill="${d.color}" stroke="${C.bg}" stroke-width="2" fill-rule="evenodd" data-tip="${tips.length-1}"${d.ci!=null?` data-ci="${d.ci}"`:''}${dim(d.ci)}/>`;
      if(d.v/tot>=0.03&&R>=50){const m=(a+a1)/2;const[lx,ly]=p(R+12,m);
        svg+=`<text x="${lx}" y="${ly+4}" font-size="11" fill="${C.label}" text-anchor="${Math.cos(m)>=0?'start':'end'}">${D.labels?esc(trunc(d.name,14))+' ':''}${pctF.format(d.v/tot)}</text>`;}
      a=a1;});
    if(r0&&items.length&&r0>26){svg+=`<text x="${cx}" y="${cy+(r0>40?-1:5)}" text-anchor="middle" font-size="${Math.min(22,Math.max(12,r0/2.6))}" font-weight="700" fill="${C.text}">${F.short(tot,isPct(s.v))}</text>${r0>40?`<text x="${cx}" y="${cy+17}" text-anchor="middle" font-size="11" fill="${C.axis}">Toplam</text>`:''}`;}
    let note='';if(cd.series.length>1)note='Pasta/halka grafikte tek seri gösterilir: '+s.name+'.';if(negs>0)note+=(note?' ':'')+'Boş, sıfır veya negatif değerler gösterilmez.';
    return{svg:wrap(H,svg,L),tips,note};
  }
  /* ---------- ağaç haritası ---------- */
  if(type==='treemap'){
    const s=first;const items=cd.cats.map((c,i)=>({name:c.label,v:s.data[i],ci:i})).filter(d=>d.v!=null&&d.v>0).sort((a,b)=>b.v-a.v);
    const H=o.H||Math.max(340,Math.min(520,W*0.5));const tot=items.reduce((a,b)=>a+b.v,0);
    const rects=squarify(items,2,titleH+4,W-4,H-titleH-6);
    rects.forEach((r,i)=>{const d=r.d,col=i<8?pal[i%pal.length]:mixHex(/^#[0-9a-f]{6}$/i.test(C.other)?C.other:'#9aa3af',Math.min(.6,(i-8)*.06),/^#[0-9a-f]{6}$/i.test(C.bg)?C.bg:'#ffffff');
      tips.push(`<b>${esc(d.name)}</b>`+tipRow(col,s.name,F.val(d.v,s))+tipRow('transparent','Pay',pctF.format(d.v/tot)));
      svg+=`<rect class="mk" x="${r.x.toFixed(1)}" y="${r.y.toFixed(1)}" width="${Math.max(0,r.w-2).toFixed(1)}" height="${Math.max(0,r.h-2).toFixed(1)}" rx="4" fill="${col}" data-tip="${tips.length-1}" data-ci="${d.ci}"${dim(d.ci)}/>`;
      if(r.w>58&&r.h>30){const mx=Math.floor((r.w-12)/6.6);svg+=`<text x="${(r.x+7).toFixed(1)}" y="${(r.y+17).toFixed(1)}" font-size="12" font-weight="600" fill="#fff" style="pointer-events:none">${esc(trunc(d.name,mx))}</text>`;
        if(r.h>46)svg+=`<text x="${(r.x+7).toFixed(1)}" y="${(r.y+33).toFixed(1)}" font-size="11.5" fill="#fff" fill-opacity=".9" style="pointer-events:none">${esc(F.short(d.v,isPct(s.v)))} · ${pctF.format(d.v/tot)}</text>`;}});
    if(!rects.length)svg+=`<text x="${W/2}" y="${H/2}" text-anchor="middle" fill="${C.faint}">Gösterilecek pozitif değer yok</text>`;
    return{svg:wrap(H,svg,{top:{svg:'',h:0},bot:{svg:'',h:0}}),tips,note:cd.series.length>1?'Ağaç haritasında tek seri gösterilir: '+s.name+'.':''};
  }
  /* ---------- ısı haritası ---------- */
  if(type==='heatmap'){
    const vis=cd.series.filter(x=>!hidden.has(x.name));const n=cd.cats.length,k=Math.max(1,vis.length);
    const labels=cd.cats.map(c=>trunc(c.label,26));const left=Math.min(W*0.35,Math.max(...labels.map(l=>l.length))*6.6+14);
    const colW=(W-left-6)/k;const colLbl=vis.map(x=>trunc(x.name,Math.max(3,Math.floor(colW/6.4))));
    const top=titleH+24;const cellH=o.H?Math.max(10,(o.H-top-6)/n):Math.max(22,Math.min(34,320/n));const H=o.H||top+n*cellH+8;
    let mn=Infinity,mx=-Infinity;vis.forEach(x=>x.data.forEach(v=>{if(v!=null&&isFinite(v)){if(v<mn)mn=v;if(v>mx)mx=v;}}));
    vis.forEach((x,j)=>{svg+=`<text x="${(left+j*colW+colW/2).toFixed(1)}" y="${top-8}" text-anchor="middle" font-size="11" fill="${C.label}"><title>${esc(x.name)}</title>${esc(colLbl[j])}</text>`;});
    cd.cats.forEach((c,i)=>{const y=top+i*cellH;
      if(cellH>=10)svg+=`<text x="${left-8}" y="${(y+cellH/2+4).toFixed(1)}" text-anchor="end" font-size="${cellH<16?10:11.5}" fill="${C.label}"${dim(i)}><title>${esc(c.label)}</title>${esc(labels[i])}</text>`;
      vis.forEach((x,j)=>{const v=x.data[i];const t=v==null||mx===mn?0.5:(v-mn)/(mx-mn);
        tips.push(`<b>${esc(c.label)}</b>`+tipRow(`rgba(${C.heat},${(0.12+0.85*t).toFixed(2)})`,x.name,F.val(v,x)));
        svg+=`<rect class="mk" x="${(left+j*colW+1).toFixed(1)}" y="${(y+1).toFixed(1)}" width="${Math.max(0,colW-2).toFixed(1)}" height="${Math.max(0,cellH-2).toFixed(1)}" rx="3" fill="${v==null?C.grid:`rgba(${C.heat},${(0.12+0.85*t).toFixed(2)})`}" data-tip="${tips.length-1}" data-ci="${i}"${dim(i)}/>`;
        if(v!=null&&colW>46&&cellH>15)svg+=`<text x="${(left+j*colW+colW/2).toFixed(1)}" y="${(y+cellH/2+4).toFixed(1)}" text-anchor="middle" font-size="10.5" fill="${t>0.55?'#fff':C.label}" style="pointer-events:none">${esc(F.short(v,isPct(x.v)))}</text>`;});});
    return{svg:wrap(H,svg,{top:{svg:'',h:0},bot:{svg:'',h:0}}),tips,note:vis.length<2?'Isı haritası en iyi, Sütunlar bölgesinde bir alan olduğunda çalışır (satır × sütun).':''};
  }
  /* ---------- kartezyen grafikler ---------- */
  const horiz=type==='hbar',stacked=type==='stack'||type==='stack100',pct100=type==='stack100',combo=type==='barline';
  const vis=cd.series.filter(s=>!hidden.has(s.name));const n=cd.cats.length,k=vis.length;
  const L=cd.series.length>1?legs(cd.series,true):{top:{svg:'',h:0},bot:{svg:'',h:0}};
  let get=(s,i)=>s.data[i];
  if(pct100){const tot=cd.cats.map((_,i)=>vis.reduce((a,s)=>a+Math.abs(s.data[i]||0),0));get=(s,i)=>tot[i]?(s.data[i]||0)/tot[i]:null;}
  let lo=Infinity,hi=-Infinity;
  if(stacked)cd.cats.forEach((_,i)=>{let p=0,m=0;vis.forEach(s=>{const v=get(s,i)||0;if(v>=0)p+=v;else m+=v;});hi=Math.max(hi,p);lo=Math.min(lo,m);});
  else vis.forEach(s=>cd.cats.forEach((_,i)=>{const v=get(s,i);if(v!=null&&isFinite(v)){if(v>hi)hi=v;if(v<lo)lo=v;}}));
  if(!isFinite(lo)){lo=0;hi=1;}
  const tgt=D.target!=null&&D.target!==''&&isFinite(+D.target)&&!pct100?+D.target:null;
  if(tgt!=null){lo=Math.min(lo,tgt);hi=Math.max(hi,tgt);}
  if(type!=='line'){lo=Math.min(lo,0);hi=Math.max(hi,0);}else if(lo>0&&lo<hi*0.35)lo=0;
  if(!pct100){if(D.yMin!=null&&D.yMin!==''&&isFinite(+D.yMin))lo=+D.yMin;if(D.yMax!=null&&D.yMax!==''&&isFinite(+D.yMax))hi=+D.yMax;}
  if(hi<=lo){hi=lo+(Math.abs(lo)||1);}
  const small=o.H&&o.H<230;
  const ticks=niceTicks(lo,hi,horiz?(W<420?4:6):(small?3:5)),d0=ticks[0],d1=ticks[ticks.length-1];
  const allPct=pct100||(vis.length>0&&vis.every(s=>isPct(s.v)));
  const fa=v=>F.axis(v,allPct);
  const fv=(v,s)=>pct100?pctF.format(v):F.val(v,s);
  const flab=(v,s)=>F.short(v,allPct);
  const cw=6.6;const labels=cd.cats.map(c=>trunc(c.label,horiz?34:26));
  const maxL=Math.max(1,...labels.map(l=>l.length));
  const yT=D.yTitle?18:0,xT=D.xTitle?18:0;
  const top=titleH+L.top.h+(small?8:14),right=horiz?40:18;
  let left,bottom,H,band,rot=false,every=1;
  if(horiz){left=Math.min(Math.max(80,W*0.38),maxL*cw+18)+yT;bottom=30+xT+L.bot.h;
    if(o.H){H=o.H;band=Math.max(8,(H-top-bottom)/n);}else{band=Math.max(26,k*15+12);H=top+n*band+bottom;}}
  else{left=Math.max(...ticks.map(t=>fa(t).length))*cw+18+yT;band=(W-left-right)/n;
    rot=maxL*cw>band-8;bottom=(rot?Math.min(o.H?o.H*0.32:150,maxL*cw*0.72+26):30)+xT+L.bot.h;
    every=rot?Math.max(1,Math.ceil(15/band)):Math.max(1,Math.ceil((maxL*cw*0.6)/band));
    if(rot){const need=labels[0].length*cw*0.77-band/2+8;if(need>left){left=Math.min(need,W*0.25);band=(W-left-right)/n;}}
    H=o.H||Math.round(Math.max(300,Math.min(480,W*0.42)))+top+bottom-40;}
  const pw=W-left-right,ph=Math.max(20,H-top-bottom);
  const V=v=>{const c=Math.max(d0,Math.min(d1,v));return horiz?left+(c-d0)/(d1-d0)*pw:top+ph-(c-d0)/(d1-d0)*ph;};
  const gridOn=D.grid!==false;
  ticks.forEach(t=>{const p=V(t);const z=t===0;
    if(horiz){if(gridOn||z)svg+=`<line x1="${p}" x2="${p}" y1="${top}" y2="${top+ph}" stroke="${z?C.zero:C.grid}"/>`;svg+=`<text x="${p}" y="${top+ph+18}" text-anchor="middle" font-size="11" fill="${C.axis}">${esc(fa(t))}</text>`;}
    else{if(gridOn||z)svg+=`<line x1="${left}" x2="${left+pw}" y1="${p}" y2="${p}" stroke="${z?C.zero:C.grid}"/>`;svg+=`<text x="${left-8}" y="${p+4}" text-anchor="end" font-size="11" fill="${C.axis}">${esc(fa(t))}</text>`;}});
  if(D.yTitle)svg+=horiz?`<text x="12" y="${top+ph/2}" transform="rotate(-90 12 ${top+ph/2})" text-anchor="middle" font-size="11.5" fill="${C.axis}">${esc(D.yTitle)}</text>`
                         :`<text x="12" y="${top+ph/2}" transform="rotate(-90 12 ${top+ph/2})" text-anchor="middle" font-size="11.5" fill="${C.axis}">${esc(D.yTitle)}</text>`;
  if(D.xTitle)svg+=`<text x="${left+pw/2}" y="${H-L.bot.h-6}" text-anchor="middle" font-size="11.5" fill="${C.axis}">${esc(D.xTitle)}</text>`;
  labels.forEach((l,i)=>{
    if(horiz){if(band<9)return;const y=top+i*band+band/2;svg+=`<text x="${left-8}" y="${y+4}" text-anchor="end" font-size="${band<16?10:11.5}" fill="${C.label}"${dim(i)}><title>${esc(cd.cats[i].label)}</title>${esc(l)}</text>`;}
    else{if(i%every)return;const x=left+i*band+band/2,y=top+ph+16;
      svg+=rot?`<text transform="translate(${x+4},${y-4}) rotate(-40)" text-anchor="end" font-size="11" fill="${C.label}"${dim(i)}><title>${esc(cd.cats[i].label)}</title>${esc(l)}</text>`
              :`<text x="${x}" y="${y}" text-anchor="middle" font-size="11" fill="${C.label}"${dim(i)}><title>${esc(cd.cats[i].label)}</title>${esc(l)}</text>`;}
  });
  const lblOn=D.labels!=null?!!D.labels:S.opts.lbl;const showLbl=lblOn&&n*Math.max(k,1)<=80;
  const catTip=(i,extra)=>`<b>${esc(cd.cats[i].label)}</b>`+(extra||'');
  const barSeries=combo?vis.slice(0,1):vis,lineSeries=combo?vis.slice(1):[];
  if(type==='bar'||type==='hbar'||combo){
    const kb=barSeries.length;const gp=band*0.16;let bw=(band-2*gp-(kb-1)*2)/Math.max(kb,1);bw=Math.max(1.5,Math.min(bw,horiz?26:56));const gw=kb*bw+(kb-1)*2;
    barSeries.forEach((s,si)=>cd.cats.forEach((c,i)=>{const v=get(s,i);if(v==null||!isFinite(v))return;
      const off=i*band+(band-gw)/2+si*(bw+2);
      tips.push(catTip(i,(combo?vis:[s]).map(x=>{const xv=get(x,i);return xv==null?'':tipRow(x.color,x.name,fv(xv,x));}).join('')));
      const d=horiz?hbarP(top+off,bw,V(0),V(v),4):vbar(left+off,bw,V(0),V(v),4);
      if(d)svg+=`<path class="mk" d="${d}" fill="${s.color}" data-tip="${tips.length-1}" data-ci="${i}"${dim(i)}/>`;
      if(showLbl){const t=flab(v,s);svg+=horiz?`<text x="${V(v)+(v<0?-5:5)}" y="${top+off+bw/2+4}" font-size="10.5" fill="${C.axis}" text-anchor="${v<0?'end':'start'}">${esc(t)}</text>`
        :`<text x="${left+off+bw/2}" y="${V(v)+(v<0?13:-5)}" font-size="10.5" fill="${C.axis}" text-anchor="middle">${esc(t)}</text>`;}
    }));
  }else if(stacked){
    const bw=Math.min(band*0.62,72);
    cd.cats.forEach((c,i)=>{let p=0,m=0;const x=left+i*band+(band-bw)/2;
      let lp=-1,ln=-1;vis.forEach((s,si)=>{const v=get(s,i)||0;if(v>0)lp=si;if(v<0)ln=si;});
      const rows=vis.map(s=>({s,v:get(s,i)})).filter(r=>r.v!=null&&r.v!==0);
      const tipAll=catTip(i,rows.map(r=>tipRow(r.s.color,r.s.name,fv(r.v,r.s))).join(''));
      vis.forEach((s,si)=>{const v=get(s,i)||0;if(!v)return;let a,b;if(v>0){a=p;b=p+v;p=b;}else{a=m;b=m+v;m=b;}
        let y0=V(a),y1=V(b);if(Math.abs(y1-y0)>3){if(v>0){if(a!==0)y0-=1;y1+=1;}else{if(a!==0)y0+=1;y1-=1;}}
        tips.push(tipAll);
        const d=vbar(x,bw,y0,y1,(si===lp||si===ln)?4:0);if(d)svg+=`<path class="mk" d="${d}" fill="${s.color}" data-tip="${tips.length-1}" data-ci="${i}"${dim(i)}/>`;
        if(showLbl&&Math.abs(y1-y0)>14)svg+=`<text x="${x+bw/2}" y="${(y0+y1)/2+4}" font-size="10" fill="#fff" text-anchor="middle" style="paint-order:stroke;pointer-events:none" stroke="rgba(0,0,0,.25)" stroke-width="2">${esc(flab(v,s))}</text>`;});
      if(showLbl&&!pct100&&p>0)svg+=`<text x="${x+bw/2}" y="${V(p)-5}" font-size="10.5" font-weight="600" fill="${C.label}" text-anchor="middle">${esc(F.short(p,allPct))}</text>`;
    });
  }
  if(type==='line'||type==='area'||combo){
    const X=i=>left+(i+0.5)*band;const smooth=!!D.smooth,markers=D.markers!==false;
    (combo?lineSeries:vis).forEach(s=>{const segs=[];let cur=[];
      cd.cats.forEach((c,i)=>{const v=get(s,i);if(v==null||!isFinite(v)){if(cur.length)segs.push(cur);cur=[];}else cur.push([X(i),V(v),v,i]);});
      if(cur.length)segs.push(cur);
      segs.forEach(sg=>{const d=linePath(sg,smooth);
        if(type==='area'){const yb=V(Math.max(d0,Math.min(0,d1))).toFixed(1);svg+=`<path d="${d}L${sg[sg.length-1][0].toFixed(1)},${yb}L${sg[0][0].toFixed(1)},${yb}Z" fill="${s.color}" fill-opacity=".14"/>`;}
        svg+=`<path d="${d}" fill="none" stroke="${s.color}" stroke-width="2.2" stroke-linejoin="round" stroke-linecap="round"/>`;
        if(markers&&(n<=60||sg.length===1))sg.forEach(p=>{svg+=`<circle cx="${p[0].toFixed(1)}" cy="${p[1].toFixed(1)}" r="${sel===p[3]?6:(n<=60?4:2.5)}" fill="${s.color}" stroke="${C.bg}" stroke-width="2"${dim(p[3])}/>`;});
        if(showLbl)sg.forEach(p=>{svg+=`<text x="${p[0]}" y="${p[1]-9}" font-size="10.5" fill="${C.axis}" text-anchor="middle">${esc(flab(p[2],s))}</text>`;});});
    });
    if(!combo){svg+=`<line data-id="xh" x1="0" x2="0" y1="${top}" y2="${top+ph}" stroke="${C.faint}" stroke-dasharray="3 3" visibility="hidden"/>`;
      cd.cats.forEach((c,i)=>{const rows=vis.map(s=>({s,v:get(s,i)})).filter(r=>r.v!=null);
        tips.push(catTip(i,rows.map(r=>tipRow(r.s.color,r.s.name,fv(r.v,r.s))).join('')||'<div class="r">Değer yok</div>'));
        svg+=`<rect x="${left+i*band}" y="${top}" width="${band}" height="${ph}" fill="transparent" data-tip="${tips.length-1}" data-x="${X(i)}" data-ci="${i}"/>`;});}
  }
  if(tgt!=null){const p=V(tgt);const lbl=(D.targetLabel||'Hedef')+': '+F.short(tgt,false);
    svg+=horiz?`<line x1="${p}" x2="${p}" y1="${top-4}" y2="${top+ph}" stroke="${C.text}" stroke-width="1.5" stroke-dasharray="6 4"/><text x="${p+4}" y="${top+8}" font-size="11" font-weight="600" fill="${C.text}">${esc(lbl)}</text>`
              :`<line x1="${left}" x2="${left+pw}" y1="${p}" y2="${p}" stroke="${C.text}" stroke-width="1.5" stroke-dasharray="6 4"/><text x="${left+pw-4}" y="${p-5}" text-anchor="end" font-size="11" font-weight="600" fill="${C.text}" style="paint-order:stroke" stroke="${C.bg}" stroke-width="3">${esc(lbl)}</text>`;}
  if(!k)svg+=`<text x="${left+pw/2}" y="${top+ph/2}" text-anchor="middle" fill="${C.faint}">Tüm seriler gizli — göstermek için açıklamadaki bir seriye tıklayın</text>`;
  return{svg:wrap(H,svg,L),tips,note:''};
}
/* Grafik olaylarını bağlar: ipucu, çizgi, açıklamaya ve kategoriye tıklama */
function bindChart(svgEl,tips,h){
  if(!svgEl)return;const tip=$('[data-id=tip]');h=h||{};
  svgEl.addEventListener('mousemove',e=>{const t=e.target.closest('[data-tip]');const xh=svgEl.querySelector('[data-id=xh],#xh');
    if(!t){tip.hidden=true;if(xh)xh.setAttribute('visibility','hidden');return;}
    tip.innerHTML=tips[+t.dataset.tip];tip.hidden=false;
    const tw=tip.offsetWidth,th=tip.offsetHeight;let x=e.clientX+14,y=e.clientY+14;
    if(x+tw>innerWidth-8)x=e.clientX-tw-14;if(y+th>innerHeight-8)y=e.clientY-th-14;
    tip.style.left=x+'px';tip.style.top=y+'px';
    if(xh&&t.dataset.x){xh.setAttribute('x1',t.dataset.x);xh.setAttribute('x2',t.dataset.x);xh.setAttribute('visibility','visible');}});
  svgEl.addEventListener('mouseleave',()=>{tip.hidden=true;});
  svgEl.addEventListener('click',e=>{const g=e.target.closest('.lg');if(g&&h.onLegend){h.onLegend(g.dataset.s);return;}
    const c=e.target.closest('[data-ci]');if(c&&h.onCat){tip.hidden=true;h.onCat(+c.dataset.ci);}});
  if(h.onCat)svgEl.style.cursor='default',svgEl.querySelectorAll('[data-ci]').forEach(el=>el.style.cursor='pointer');
}
function renderChart(P,out){
  const cd=chartData(P);
  out.innerHTML='<div class="chartCard"><div class="chost"></div></div><div class="note cnote"></div>';
  const host=$('.chost',out);const W=Math.max(380,Math.floor(host.clientWidth));
  const r=drawChart(cd,W);host.innerHTML=r.svg;LASTP={P,cd,svg:r.svg};
  const notes=[cd.note,r.note,P.implicit&&(P.rowsI.length||P.colsI.length)?'Değerler alanı boş olduğu için kayıt sayısı çiziliyor.':'',cd.series.length>1&&!['pie','donut','treemap','heatmap'].includes(S.chart)?'Açıklamadaki bir seriye tıklayarak gizleyip gösterebilirsiniz.':''].filter(Boolean);
  $('.cnote',out).textContent=notes.join(' ');
  bindChart($('svg',host),r.tips,{onLegend:s=>{if(S.hidden.has(s))S.hidden.delete(s);else S.hidden.add(s);renderMain();}});
}

/* ============================== Ham veri / detay ============================== */
function rawTableHTML(recs,limit){
  let h='<table class="raw"><thead><tr>'+S.fields.map(f=>`<th><span class="ft t-${f.type}" style="display:inline-block;margin-right:6px">${TYPE_TAG[f.type]}</span>${esc(f.name)}</th>`).join('')+'</tr></thead><tbody>';
  const n=Math.min(limit,recs.length);
  for(let i=0;i<n;i++){const r=recs[i];h+='<tr>'+S.fields.map(f=>`<td class="${f.type==='number'?'n':''}">${esc(fmtCell(r[f.i],f.type))}</td>`).join('')+'</tr>';}
  return h+'</tbody></table>';
}
function renderRaw(out){
  const filt=compileFilters();const recs=S.data.filter(filt);
  out.innerHTML=`<div class="note" style="margin-top:0">Filtre sonrası ${fmtInt(recs.length)} kayıt${recs.length>500?' — ilk 500 kayıt gösteriliyor':''}. Alan türü yanlış algılandıysa soldaki alana tıklayıp <b>Veri türü</b>'nü değiştirebilirsiniz.</div>`+rawTableHTML(recs,500);
  LASTP={raw:recs};
}
function drill(ri,ci){
  if(!LASTP||!LASTP.T)return;const{P,T}=LASTP;const r=T.meta[ri],c=T.vcols[ci];if(!r||!c)return;
  const filt=compileFilters();const cparts=c.ck===TOTAL||c.ck===''?null:c.ck.split(SEP);
  const measure=P.vals[c.j],sh=measure.fd.type==='date'&&(measure.agg==='min'||measure.agg==='max')?'v':measure.show;
  const rkeys=sh==='rr'&&r.parts.length?P.runningKeys(r.parts,'rr'):null;
  const ckeys=sh==='rc'&&cparts?P.runningKeys(cparts,'rc'):null;
  const recs=S.data.filter(row=>{if(!filt(row))return false;
    for(let l=0;l<r.parts.length;l++){const k=dimKey(P.rowsI[l],row);if(rkeys&&l===r.parts.length-1?!rkeys.has(k):k!==r.parts[l])return false;}
    if(cparts)for(let l=0;l<cparts.length;l++){const k=dimKey(P.colsI[l],row);if(ckeys&&l===cparts.length-1?!ckeys.has(k):k!==cparts[l])return false;}return true;});
  const crumbs=[...r.parts.map((k,l)=>P.rowsI[l].f+': '+labelOf(P.rowsI[l],k)),...(cparts?cparts.map((k,l)=>P.colsI[l].f+': '+labelOf(P.colsI[l],k)):[])];
  const lbl=(it,k)=>k===BLANK?null:labelOf(it,k);
  const info={rows:Object.fromEntries(r.parts.map((k,l)=>[P.rowsI[l].f,lbl(P.rowsI[l],k)])),cols:cparts?Object.fromEntries(cparts.map((k,l)=>[P.colsI[l].f,lbl(P.colsI[l],k)])):{},
    measure:P.valName(c.j),value:P.val(r.rid,c.ck,c.j),isTotal:r.kind==='sub'||r.kind==='gt'||c.ck===TOTAL,count:recs.length,records:()=>recs.map(toObj)};
  if(emit('cellClick',info)===false)return;
  openModal('Detay — '+fmtInt(recs.length)+' kayıt',`<div class="small" style="margin-bottom:10px">${hq('detay','Hücre detayı')} ${crumbs.length?esc(crumbs.join('  ·  ')):'Tüm kayıtlar'}${rkeys||ckeys?' · Birikime dahil önceki değerler de gösteriliyor':''}${recs.length>1000?' — ilk 1.000 kayıt gösteriliyor':''}</div>
    <div style="margin-bottom:10px"><button class="btn" data-id="drillX">Excel'e aktar (.xlsx)</button></div><div style="overflow:auto">${rawTableHTML(recs,1000)}</div>`,true);
  $('[data-id=drillX]').onclick=()=>exportRecs(recs,'detay');
}

/* ============================== Ana görünüm ============================== */
function render(){renderHeader();renderFields();renderZones();renderToolbar();renderMain();}
function renderHeader(){
  $('[data-id=dsInfo]').innerHTML=S.data.length?`<b>${esc(S.name)}</b> · ${fmtInt(S.data.length)} kayıt · ${S.fields.length} alan`:'Veri yüklenmedi';
  $('[data-id=bExp]').disabled=!S.data.length;
}
function renderFields(){
  const q=($('[data-id=fSearch]').value||'').toLocaleLowerCase('tr');const used=new Set([...S.rows,...S.cols,...S.vals,...S.filt].map(x=>x.f));
  $('[data-id=bCalc]').disabled=!S.data.length;
  if(!S.data.length){$('[data-id=fieldList]').innerHTML='<div class="zempty" style="padding:10px 6px">Önce bir veri kaynağı yükleyin.</div>';return;}
  const match=n=>!q||n.toLocaleLowerCase('tr').includes(q);
  const item=(f,key)=>{const u=used.has(key);const filt=f.i>=0&&filterActive(f.name);
    return `<div class="fld${u?' used':''}" draggable="true" data-f="${esc(key)}" title="${esc(f.calc?f.name+' = '+f.calc.formula:f.name)} — sürükleyin veya tıklayın">
    <span class="ft t-${f.type}">${TYPE_TAG[f.type]}</span><span class="fn">${esc(f.name)}</span>${f.calc&&f.type!=='calc'?'<span class="fx" title="Hesaplanan alan">ƒx</span>':''}${f.i<0?'':`<button class="ffb${filt?' on':''}" data-ff="1" title="${filt?'Filtre uygulanmış — düzenle':'Filtrele'}">${FUNNEL}</button>`}${u?'<span class="fdot"></span>':''}</div>`;};
  let h=match('Kayıt Sayısı')?item({name:'Kayıt Sayısı',i:-1,type:'count'},COUNT_F):'';
  h+=S.fields.filter(f=>!f.calc&&match(f.name)).map(f=>item(f,f.name)).join('');
  const calcs=S.calc.filter(c=>match(c.name));
  if(calcs.length){h+=`<div class="fsep">Hesaplanan alanlar ${hq('hesaplanan','Hesaplanan alanlar')}</div>`;
    h+=calcs.map(c=>{if(c.err)return `<div class="fld err" data-f="${esc(c.name)}" title="${esc(c.err)}"><span class="ft t-calc">ƒx</span><span class="fn">${esc(c.name)}</span><span style="color:var(--danger)" title="${esc(c.err)}">⚠</span></div>`;
      if(c.level==='agg')return item({name:c.name,i:-2,type:'calc',calc:c},c.name);
      const f=S.fields.find(x=>x.name===c.name);return f?item(f,f.name):'';}).join('');}
  $('[data-id=fieldList]').innerHTML=h||'<div class="zempty" style="padding:10px 6px">Eşleşen alan yok.</div>';
}
function chipBadge(z,it){
  const fd=fieldOf(it.f);
  if(z==='vals')return '';
  if(fd&&fd.type==='date'&&z!=='filt')return GRP[it.grp||'ym'];
  if(it.sort==='vdesc'||it.sort==='vasc')return it.sort==='vdesc'?'↓ değer':'↑ değer';
  if(it.sort==='desc')return 'Z→A';
  return '';
}
function renderZones(){
  for(const z of ['cols','rows','vals']){
    const box=$(`.zone[data-z=${z}] .chips`);
    box.innerHTML=S[z].length?S[z].map((it,i)=>`<div class="chip" draggable="true" data-z="${z}" data-i="${i}" title="Ayarlar için tıklayın">
      <span class="cn">${esc(z==='vals'?valName(it):it.f)}</span><span class="cb">${esc(chipBadge(z,it))}</span>${filterActive(it.f)?'<span class="cf" title="Filtre uygulanmış" style="display:inline-flex">'+FUNNEL+'</span>':''}<button class="cx" data-x="1" title="Kaldır">×</button></div>`).join('')
      :`<div class="zempty">${{cols:'Sütun başlığı olacak alanları buraya sürükleyin',rows:'Satır başlığı olacak alanları buraya sürükleyin',vals:'Hesaplanacak değerleri buraya sürükleyin'}[z]}</div>`;
  }
}
function renderToolbar(){
  $$('[data-id=views] button').forEach(b=>b.classList.toggle('on',b.dataset.v===S.view));
  $('[data-id=tblOpts]').style.display=S.view==='table'?'':'none';
  $('[data-id=chOpts]').style.display=S.view==='chart'?'':'none';
  $('[data-id=pv]').classList.toggle('raw',S.view==='raw'||S.view==='pano'||!S.data.length);
  $('.app').classList.toggle('pano-mode',S.view==='pano'&&!!S.data.length);
  const pb=$('[data-id=bPanel]');if(pb)pb.style.visibility=S.view==='pano'?'hidden':'';
  const pin=$('[data-id=bPin]');if(pin)pin.style.display=(S.view==='table'||S.view==='chart')&&S.data.length?'':'none';
  const cl=$('[data-id=bClear]');if(cl)cl.style.display=S.view==='pano'?'none':'';
  $$('[data-o]').forEach(el=>{const k=el.dataset.o;if(k==='chart')el.value=S.chart;else if(el.type==='checkbox')el.checked=!!S.opts[k];else el.value=String(S.opts[k]);});
}
function renderFilterBar(){
  const bar=$('[data-id=fbar]');const act=Object.keys(S.filters).filter(f=>filterActive(f)&&fieldOf(f));
  if(!S.data.length||!act.length||S.view==='pano'){bar.hidden=true;bar.innerHTML='';return;}
  bar.hidden=false;
  bar.innerHTML='<span>Etkin filtreler:</span>'+hq('filtre','Filtreler')+act.map(f=>{const d=filterDesc(f);
    return `<span class="fchip" data-fe="${esc(f)}" title="Düzenlemek için tıklayın">${FUNNEL}<b>${esc(f)}</b>: ${esc(d)}<button data-fc="${esc(f)}" title="Filtreyi kaldır">×</button></span>`;}).join('')
    +(act.length>1?'<button class="btn ghost" data-fca style="padding:2px 8px;font-size:12px">Tümünü temizle</button>':'');
}
$('[data-id=fbar]').addEventListener('click',e=>{
  const c=e.target.closest('[data-fc]');if(c){delete S.filters[c.dataset.fc];S.collapsed.clear();render();return;}
  if(e.target.closest('[data-fca]')){S.filters={};S.collapsed.clear();render();return;}
  const ch=e.target.closest('[data-fe]');if(ch)openFilter(ch.dataset.fe,ch);
});
function renderMain(){
  queueMicrotask(emitChange);
  const out=$('[data-id=out]');$('[data-id=tip]').hidden=true;renderFilterBar();renderToolbar();
  if(!S.data.length&&!VIS.source){out.innerHTML=`<div class="hint">${esc(OPT.emptyText||'Veri bekleniyor…')}</div>`;$('[data-id=status]').textContent='';return;}
  if(!S.data.length){
    out.innerHTML=`<div class="empty">
      <svg width="64" height="64" viewBox="0 0 24 24"><rect x="2" y="2" width="20" height="20" rx="5" fill="#e8f1fc"/><rect x="6" y="12" width="3" height="6" rx="1" fill="#257de0"/><rect x="10.5" y="8" width="3" height="10" rx="1" fill="#00b894"/><rect x="15" y="5" width="3" height="13" rx="1" fill="#f47230"/></svg>
      <h2>Verinizi yükleyin, raporunuzu sürükle-bırak ile oluşturun</h2>
      <div>Excel, CSV, JSON dosyaları, kopyala-yapıştır veya JSON/CSV döndüren bir web servisi kullanabilirsiniz. Dosyayı bu pencereye sürükleyip bırakmanız da yeterli.</div>
      <div class="cards">
        <div class="card" data-open="file"><b>📄 Dosya</b><small>Excel (.xlsx), CSV, TSV, TXT, JSON</small></div>
        <div class="card" data-open="paste"><b>📋 Yapıştır</b><small>Excel'den kopyalanan hücreler veya metin</small></div>
        <div class="card" data-open="api"><b>🌐 Web / API</b><small>JSON veya CSV döndüren adres</small></div>
        <div class="card" data-open="sample"><b>✨ Örnek veri</b><small>2.600 satırlık satış verisiyle deneyin</small></div>
      </div>
      <div class="small" style="margin-top:22px">Veriler yalnızca tarayıcınızda işlenir; hiçbir yere gönderilmez. · <a style="color:var(--accent);cursor:pointer" data-help="baslangic">Nasıl kullanılır?</a></div></div>`;
    $('[data-id=status]').textContent='';return;
  }
  if(S.view==='pano'){renderPano(out);return;}
  if(S.view==='raw'){renderRaw(out);$('[data-id=status]').textContent=`${fmtInt(S.data.length)} kayıt · ${S.fields.length} alan`;return;}
  if(!S.rows.length&&!S.cols.length&&!S.vals.length){
    out.innerHTML=`<div class="hint"><b>Raporunuzu oluşturmaya başlayın</b><br><br>Soldaki listeden alanları tablonun <b>üstündeki Sütunlar</b>, <b>solundaki Satırlar</b> ve sol alttaki <b>Değerler</b> bölgesine sürükleyin.<br>Filtrelemek için alanın yanındaki huni simgesine tıklayın. Bir alana tıklayarak da hangi bölgeye ekleneceğini seçebilirsiniz.<br><br><span class="small">Örnek: Satırlar → Bölge, Sütunlar → Tarih (Yıl), Değerler → Toplam: Tutar</span><br><br><button class="btn" data-help="baslangic">Yardımı aç</button></div>`;
    $('[data-id=status]').textContent=`${fmtInt(S.data.length)} kayıt`;LASTP=null;return;
  }
  const P=compute();
  if(S.view==='chart')renderChart(P,out);else renderTable(P,out);
  renderStatus(P);
}
function renderStatus(P){
  P=P||(renderStatus.P);if(!P||!S.data.length)return;renderStatus.P=P;
  const fc=Object.keys(S.filters).filter(filterActive).length;
  $('[data-id=status]').textContent=(S.curView?`Görünüm: ${S.curView} · `:'')+`${fmtInt(P.nRec)} / ${fmtInt(S.data.length)} kayıt${fc?` · ${fc} filtre etkin`:''} · ${fmtInt(P.dataRows.length)} satır × ${fmtInt(P.hasC?P.colKeys.length:1)} sütun · ${P.ms.toFixed(0)} ms`;
}

/* ============================== Alan yerleştirme ============================== */
function place(z,d,idx){
  const fd=fieldOf(d.f);if(!fd)return;
  if(d.f===COUNT_F&&z!=='vals'){toast('Kayıt Sayısı yalnızca Değerler bölgesinde kullanılabilir.');return;}
  if(fd.type==='calc'&&z!=='vals'){toast('Toplamlar üzerinden hesaplanan alanlar yalnızca Değerler bölgesinde kullanılabilir.',3500);return;}
  let item=null;
  if(d.from){item=S[d.from].splice(d.idx,1)[0];if(d.from===z&&d.idx<idx)idx--;}
  if(z==='vals'){if(!item||d.from!=='vals')item={f:d.f,agg:defAgg(fd),show:'v'};}
  else{
    if(!item||d.from==='vals')item={f:d.f};
    if(z!=='filt'){item.sort=item.sort||'asc';if(fd.type==='date')item.grp=item.grp||'ym';}
    for(const zz of ['rows','cols']){const k=S[zz].findIndex(x=>x.f===d.f);if(k>-1){S[zz].splice(k,1);if(zz===z&&k<idx)idx--;}}
  }
  idx=Math.max(0,Math.min(idx,S[z].length));
  S[z].splice(idx,0,item);
  S.collapsed.clear();
  render();
}
function removeItem(z,i){const it=S[z][i];S[z].splice(i,1);if(z==='filt'&&it)delete S.filters[it.f];S.collapsed.clear();render();}

/* ============================== Açılır menüler ============================== */
const pop=$('[data-id=pop]');let popCtx=null;
function openPop(anchor,html,handler){
  pop.innerHTML=html;pop.hidden=false;popCtx={handler,anchor};
  const r=anchor.getBoundingClientRect();const pw=pop.offsetWidth,ph=pop.offsetHeight;
  let x=r.left,y=r.bottom+4;if(x+pw>innerWidth-8)x=innerWidth-pw-8;if(y+ph>innerHeight-8)y=Math.max(8,r.top-ph-4);
  pop.style.left=Math.max(8,x)+'px';pop.style.top=y+'px';
}
function closePop(){pop.hidden=true;popCtx=null;}
pop.addEventListener('click',e=>{const b=e.target.closest('[data-act]');if(b&&popCtx&&popCtx.handler)popCtx.handler(b.dataset.act,b,e);});
listen(document,'mousedown',e=>{if(!pop.hidden&&!pop.contains(e.target)&&!(popCtx&&popCtx.anchor.contains(e.target)))closePop();});
listen(document,'keydown',e=>{if(e.key==='Escape'){if(!$('[data-id=help]').hidden)$('[data-id=help]').hidden=true;else if(!pop.hidden)closePop();else if(!$('[data-id=modal]').hidden)closeModal();}});
const pi=(act,label,on,cls)=>`<button class="pi${on?' on':''}${cls?' '+cls:''}" data-act="${act}">${label}</button>`;

function fieldMenu(f,el){
  const fd=fieldOf(f);const cdef=S.calc.find(c=>c.name===f);
  let h=`<div class="ph">${esc(f===COUNT_F?'Kayıt Sayısı':f)}</div>`;
  if(cdef)h+=`<div class="small" style="padding:0 8px 6px;max-width:290px;white-space:normal;${cdef.err?'color:var(--danger)':''}">${cdef.err?'⚠ '+esc(cdef.err):'<code style="font-size:11px">'+esc(cdef.formula)+'</code>'}</div>`;
  if(fd&&(f===COUNT_F||fd.type==='calc'))h+=pi('add:vals','Değerlere ekle');
  else if(fd)h+=pi('add:rows','Satırlara ekle')+pi('add:cols','Sütunlara ekle')+pi('add:vals','Değerlere ekle')+'<hr>'+pi('filter','Filtrele…'+(filterActive(f)?' (etkin)':''));
  if(cdef)h+='<hr>'+pi('cedit','Hesaplanan alanı düzenle…')+pi('cdel','Sil',false,'danger');
  else if(fd&&f!==COUNT_F)h+='<div class="pl">Veri türü '+hq('alanlar','Veri türleri')+'</div>'+['text','number','date'].map(t=>pi('type:'+t,TYPE_LBL[t],fd.type===t)).join('');
  openPop(el,h,act=>{
    if(act.startsWith('add:')){closePop();const z=act.slice(4);place(z,{f},S[z].length);}
    else if(act==='filter'){openFilter(f,el);}
    else if(act==='cedit'){closePop();openCalc(f);}
    else if(act==='cdel'){closePop();removeCalc(f);toast(`"${f}" silindi.`);}
    else if(act.startsWith('type:')){closePop();setType(fd,act.slice(5));}
  });
}
function setType(fd,t){
  if(fd.type===t)return;fd.type=t;
  let bad=0;S.data.forEach((r,k)=>{const v=conv(S.raw[k][fd.i],t);r[fd.i]=v;if(v==null&&S.raw[k][fd.i]!=null&&S.raw[k][fd.i]!=='')bad++;});
  for(const z of ['rows','cols'])S[z].forEach(it=>{if(it.f===fd.name){if(t==='date')it.grp=it.grp||'ym';else delete it.grp;}});
  S.vals.forEach(v=>{if(v.f===fd.name&&!AGG_BY_TYPE[t].includes(v.agg))v.agg=defAgg(fd);});
  delete S.filters[fd.name];applyCalcs();cleanupLayout();render();
  toast(`"${fd.name}" ${TYPE_LBL[t].toLocaleLowerCase('tr')} olarak ayarlandı.`+(bad?` ${fmtInt(bad)} değer dönüştürülemedi ve boş sayılacak.`:''),4000);
}
function chipMenu(z,i,el){
  const it=S[z][i];const fd=fieldOf(it.f);
  if(z==='filt'){openFilter(it.f,el);return;}
  let h=`<div class="ph">${esc(z==='vals'?valName(it):it.f)}</div>`;
  if(z==='vals'){
    h+='<div class="pl">Özetleme '+hq('degerler','Özetleme')+'</div>'+AGG_BY_TYPE[fd.type].map(a=>pi('agg:'+a,AGG[a],it.agg===a)).join('');
    h+='<div class="pl">Değeri göster '+hq('gosterim','Değer gösterimi')+'</div>'+Object.keys(SHOW).filter(s=>!((s==='rr'||s==='rc')&&fd.type==='date'&&(it.agg==='min'||it.agg==='max'))).map(s=>pi('show:'+s,SHOW[s],(it.show||'v')===s)).join('');
    h+='<hr>'+pi('dup','Bu değeri çoğalt')+pi('rm','Kaldır',false,'danger');
  }else{
    if(fd.type==='date')h+='<div class="pl">Tarih gruplama '+hq('tarih','Tarih gruplama')+'</div>'+Object.keys(GRP).map(g=>pi('grp:'+g,GRP[g],(it.grp||'ym')===g)).join('');
    h+='<div class="pl">Sıralama '+hq('siralama','Sıralama')+'</div>'+Object.keys(SORT).map(s=>pi('sort:'+s,SORT[s],(it.sort||'asc')===s)).join('');
    h+='<hr>'+pi('filter','Filtrele…'+(filterActive(it.f)?' (etkin)':''));
    h+=pi('move:'+(z==='rows'?'cols':'rows'),z==='rows'?'Sütunlara taşı':'Satırlara taşı')+pi('rm','Kaldır',false,'danger');
  }
  openPop(el,h,act=>{
    const[a,v]=act.split(':');
    if(a==='agg'){it.agg=v;if(fd.type==='date'&&(v==='min'||v==='max')&&(it.show==='rr'||it.show==='rc'))it.show='v';}else if(a==='show'){it.show=v;}else if(a==='grp'){it.grp=v;S.collapsed.clear();}
    else if(a==='sort'){it.sort=v;}
    else if(a==='dup'){S.vals.splice(i+1,0,{...it,agg:it.agg==='sum'&&fd.type==='number'?'avg':it.agg});}
    else if(a==='filter'){openFilter(it.f,el);return;}
    else if(a==='move'){closePop();place(v,{f:it.f,from:z,idx:i},S[v].length);return;}
    else if(a==='rm'){closePop();removeItem(z,i);return;}
    closePop();render();
  });
}
function openFilter(f){
  const fd=fieldOf(f);if(!fd||fd.i<0)return;
  let cur=S.filters[f]?JSON.parse(JSON.stringify(S.filters[f])):null;
  const isD=fd.type==='date',isN=fd.type==='number';
  const toIn=v=>v==null?'':isD?new Date(v).toISOString().slice(0,10):String(v);
  if(cur&&cur.mode==='range'){
    const mx=cur.max!=null?(isD?cur.max-86399999:cur.max):null;
    cur=cur.min!=null&&cur.max!=null?{mode:'cond',op:'between',v:toIn(cur.min),v2:toIn(mx)}:cur.min!=null?{mode:'cond',op:'gte',v:toIn(cur.min)}:{mode:'cond',op:'lte',v:toIn(mx)};
  }
  const counts=new Map();const others=compileFilters(f);let base=0;
  for(const r of S.data){if(!others(r))continue;base++;const k=rawKey(r[fd.i]);counts.set(k,(counts.get(k)||0)+1);}
  for(const r of S.data){const k=rawKey(r[fd.i]);if(!counts.has(k))counts.set(k,0);}
  const keys=[...counts.keys()].sort(cmpKey);
  const lab=k=>k===BLANK?'(Boş)':isD?fmtDate(+k,false):isN?nf(0,4).format(+k):k;
  const ops=OPS_BY_TYPE[fd.type]||OPS_BY_TYPE.text;
  const c0=cur&&cur.mode==='cond'?cur:{op:'in',vals:[],v:'',v2:''};
  let tab=cur&&cur.mode==='cond'?'cond':'list';
  const inpType=isD?'date':'text';
  openModal('Filtre: '+f,`<div class="fdlg">
    <div class="tabs" data-id="fTabs"><button data-ft="list">Değer listesi</button><button data-ft="cond">Koşul (IN, içerir, &gt;, …)</button><span style="flex:1"></span><span style="align-self:center">${hq('filtre','Filtreler')}</span></div>
    <div data-fp="list">
      <input type="search" class="inp" data-id="fSrch" placeholder="Değer ara…">
      <div class="links" style="margin-top:8px"><a data-fa="all">Tümünü seç</a><a data-fa="none">Hiçbirini seçme</a><a data-fa="inv">Tersine çevir</a><span style="flex:1"></span><span class="small" data-id="fSelInfo"></span></div>
      <div class="fvals" data-id="fVals"></div>
      <div class="small">Sağdaki sayılar, diğer filtreler uygulandıktan sonraki kayıt sayısıdır.</div>
    </div>
    <div data-fp="cond" hidden>
      <div class="frow"><select class="inp" data-id="fOp" style="width:auto;min-width:260px">${ops.map(o=>`<option value="${o}">${esc(COND_OPS[o].l)}</option>`).join('')}</select></div>
      <div data-id="fInBox">
        <textarea class="inp" data-id="fList" spellcheck="false" placeholder="Her satıra bir değer yazın veya Excel'den bir sütun yapıştırın.&#10;Şu biçimler de kabul edilir:  Ege; Marmara   ·   ('Ege', 'Marmara')&#10;Boş değerler için: (Boş)">${esc((c0.vals||[]).join('\n'))}</textarea>
        <div class="links" style="margin-top:6px"><a data-fa="fromsel">Değer listesinde işaretlileri buraya al</a><a data-fa="clr">Listeyi temizle</a></div>
      </div>
      <div data-id="fOneBox" class="frow"><input class="inp" data-id="fV" type="${inpType}" ${isN?'inputmode="decimal"':''} value="${esc(c0.v??'')}" placeholder="Değer"><span data-id="fAnd" class="small">ile</span><input class="inp" data-id="fV2" type="${inpType}" ${isN?'inputmode="decimal"':''} value="${esc(c0.v2??'')}" placeholder="Değer"></div>
      <div class="small">Karşılaştırmalar büyük/küçük harfe duyarsızdır.${isN?' Sayılarda 1.234,5 veya 1234.5 yazabilirsiniz.':''}${isD?' Tarihlerde gün düzeyinde karşılaştırılır (gg.aa.yyyy de yazabilirsiniz).':''}</div>
    </div>
    <div class="finfo" data-id="fInfo"></div>
    <div class="frow" style="justify-content:flex-end;margin-top:14px"><button class="btn" data-id="fClr" style="margin-right:auto">Filtreyi kaldır</button><button class="btn" data-close>İptal</button><button class="btn pri" data-id="fApply">Uygula</button></div>
  </div>`,'sm');
  const inMode=!!(cur&&cur.mode==='list'&&Array.isArray(cur.in));
  const inSet=inMode?listKeySet(fd,cur.in):null,exSet=cur&&cur.mode==='list'&&!inMode?listKeySet(fd,cur.ex):null;
  const sel=new Set(keys.filter(k=>inMode?inSet.has(k):!(exSet&&exSet.has(k))));
  $('[data-id=fOp]').value=ops.includes(c0.op)?c0.op:'in';
  const draft=()=>{if(tab==='list')return inMode&&sel.size?(sel.size===keys.length?{mode:'list',ex:[]}:{mode:'list',in:keys.filter(k=>sel.has(k))}):{mode:'list',ex:keys.filter(k=>!sel.has(k))};
    const op=$('[data-id=fOp]').value;return{mode:'cond',op,vals:(op==='in'||op==='notin')?parseInList($('[data-id=fList]').value):[],v:$('[data-id=fV]').value.trim(),v2:$('[data-id=fV2]').value.trim()};};
  const info=()=>{const d=draft();let n=base,extra='';
    const act=d.mode==='list'?(d.in?d.in.length>0:d.ex.length>0):condActive(d);
    if(act){const pr=d.mode==='list'?(d.in?(s=>r=>s.has(rawKey(r[fd.i])))(new Set(d.in)):(ex=>r=>!ex.has(rawKey(r[fd.i])))(new Set(d.ex))):condPred(fd,d);n=0;for(const r of S.data)if(others(r)&&pr(r))n++;}
    if(d.mode==='cond'&&(d.op==='in'||d.op==='notin')&&d.vals.length){const nz=condNorm(fd.type);const have=new Set();let hasBlank=false;
      for(const r of S.data){const x=r[fd.i];if(x==null)hasBlank=true;else have.add(nz(x));}
      const miss=d.vals.filter(v=>isBlankTok(v)?!hasBlank:!have.has(nz(v)));
      extra=`<div style="margin-top:4px">Listede ${fmtInt(d.vals.length)} değer var${miss.length?`; <span class="miss">${fmtInt(miss.length)} tanesi veride bulunamadı: ${esc(miss.slice(0,6).join(', '))}${miss.length>6?' …':''}</span>`:'; hepsi veride bulundu.'}</div>`;}
    $('[data-id=fInfo]').innerHTML=(act?`Bu filtreyle <b>${fmtInt(n)}</b> kayıt kalıyor`:`Filtre yok — <b>${fmtInt(base)}</b> kayıt`)+` <span style="color:var(--faint)">(diğer filtreler uygulandıktan sonra ${fmtInt(base)} kayıt)</span>`+extra;};
  const drawList=()=>{const q=($('[data-id=fSrch]').value||'').toLocaleLowerCase('tr');const box=$('[data-id=fVals]');
    const vis=keys.filter(k=>!q||lab(k).toLocaleLowerCase('tr').includes(q));
    box.innerHTML=vis.slice(0,1000).map(k=>`<div class="fval"><label><input type="checkbox" data-k="${esc(k)}"${sel.has(k)?' checked':''}><span>${esc(lab(k))}</span><small>${fmtInt(counts.get(k))}</small></label><button type="button" class="btn sm" data-only="${esc(k)}" aria-label="Yalnızca ${esc(lab(k))} seç">Yalnızca</button></div>`).join('')+(vis.length>1000?`<div class="small" style="padding:4px">+${fmtInt(vis.length-1000)} değer daha — aramayı daraltın veya Koşul sekmesini kullanın</div>`:'')+(!vis.length?'<div class="small" style="padding:4px">Eşleşme yok</div>':'');
    box._vis=vis;$('[data-id=fSelInfo]').textContent=`${fmtInt(sel.size)} / ${fmtInt(keys.length)} seçili`;};
  const opUI=()=>{const op=$('[data-id=fOp]').value;const isIn=op==='in'||op==='notin',none=op==='blank'||op==='notblank';
    $('[data-id=fInBox]').hidden=!isIn;$('[data-id=fOneBox]').style.display=isIn||none?'none':'flex';$('[data-id=fV2]').style.display=$('[data-id=fAnd]').style.display=op==='between'?'':'none';
    const txt=['contains','notcontains','starts','ends'].includes(op);$('[data-id=fV]').type=txt?'text':inpType;$('[data-id=fV]').placeholder=op==='between'?'En az':'Değer';$('[data-id=fV2]').placeholder='En çok';};
  const setTab=t=>{tab=t;$$('[data-id=fTabs] [data-ft]').forEach(b=>b.classList.toggle('on',b.dataset.ft===t));$$('[data-fp]').forEach(p=>p.hidden=p.dataset.fp!==t);info();
    setTimeout(()=>{const el=t==='list'?$('[data-id=fSrch]'):(($('[data-id=fOp]').value==='in'||$('[data-id=fOp]').value==='notin')?$('[data-id=fList]'):$('[data-id=fV]'));el&&el.focus();},20);};
  $('[data-id=fTabs]').onclick=e=>{const b=e.target.closest('[data-ft]');if(b)setTab(b.dataset.ft);};
  $('[data-id=fSrch]').addEventListener('input',drawList);
  $('[data-id=fVals]').addEventListener('change',e=>{const k=e.target.dataset.k;if(k==null)return;e.target.checked?sel.add(k):sel.delete(k);$('[data-id=fSelInfo]').textContent=`${fmtInt(sel.size)} / ${fmtInt(keys.length)} seçili`;info();});
  $('[data-id=fVals]').addEventListener('click',e=>{const b=e.target.closest('[data-only]');if(!b)return;sel.clear();sel.add(b.dataset.only);drawList();info();});
  $('[data-id=mBody]').addEventListener('click',e=>{const a=e.target.closest('[data-fa]');if(!a)return;const act=a.dataset.fa;
    if(act==='all'||act==='none'||act==='inv'){($('[data-id=fVals]')._vis||keys).forEach(k=>{if(act==='all')sel.add(k);else if(act==='none')sel.delete(k);else sel.has(k)?sel.delete(k):sel.add(k);});drawList();info();}
    else if(act==='fromsel'){const pick=keys.filter(k=>sel.has(k));$('[data-id=fList]').value=(pick.length===keys.length?[]:pick).map(lab).join('\n');if(pick.length===keys.length)toast('Değer listesinde tüm değerler seçili; önce istediklerinizi işaretleyin.');info();}
    else if(act==='clr'){$('[data-id=fList]').value='';info();}});
  let it;const later=()=>{clearTimeout(it);it=setTimeout(info,160);};
  ['[data-id=fList]','[data-id=fV]','[data-id=fV2]'].forEach(id=>$(id).addEventListener('input',later));
  $('[data-id=fOp]').addEventListener('change',()=>{opUI();info();});
  $('[data-id=fClr]').onclick=()=>{delete S.filters[f];S.collapsed.clear();closeModal();render();};
  $('[data-id=fApply]').onclick=()=>{const d=draft();if((d.mode==='list'&&(d.in?d.in.length:d.ex.length))||(d.mode==='cond'&&condActive(d)))S.filters[f]=d;else delete S.filters[f];
    if(d.mode==='list'&&((d.in&&!d.in.length)||(d.ex&&d.ex.length===keys.length))){toast('Hiçbir değer seçilmedi; tablo boş görünecek.',3500);}
    S.collapsed.clear();closeModal();render();};
  drawList();opUI();setTab(tab);
}

/* ============================== Sürükle-bırak ============================== */
const aside=$('aside');
ROOT.addEventListener('dragstart',e=>{
  const fe=e.target.closest('.fld'),ce=e.target.closest('.chip');
  if(ce){const z=ce.dataset.z,i=+ce.dataset.i;drag={f:S[z][i].f,from:z,idx:i};}
  else if(fe){if(fe.classList.contains('err')){e.preventDefault();return;}drag={f:fe.dataset.f,from:null};}
  else return;
  e.dataTransfer.effectAllowed='move';try{e.dataTransfer.setData('text/plain',drag.f);}catch(er){}
  closePop();
});
function clearIns(){$$('.ins-before').forEach(x=>x.classList.remove('ins-before'));$$('.ins-end').forEach(x=>x.classList.remove('ins-end'));$$('.zone.over').forEach(x=>x.classList.remove('over'));}
function dropIndex(zone,x,y){const hz=zone.classList.contains('hz');const chips=$$('.chip',zone);
  for(let i=0;i<chips.length;i++){const r=chips[i].getBoundingClientRect();
    if(hz){if(y<r.top)return i;if(y<=r.bottom&&x<r.left+r.width/2)return i;}else if(y<r.top+r.height/2)return i;}
  return chips.length;}
$$('.zone').forEach(zone=>{
  zone.addEventListener('dragover',e=>{if(!drag)return;e.preventDefault();e.dataTransfer.dropEffect='move';clearIns();zone.classList.add('over');
    const i=dropIndex(zone,e.clientX,e.clientY);const chips=$$('.chip',zone);if(i<chips.length)chips[i].classList.add('ins-before');else $('.chips',zone).classList.add('ins-end');});
  zone.addEventListener('dragleave',e=>{if(!zone.contains(e.relatedTarget))zone.classList.remove('over');});
  zone.addEventListener('drop',e=>{if(!drag)return;e.preventDefault();e.stopPropagation();const i=dropIndex(zone,e.clientX,e.clientY);const d=drag;drag=null;clearIns();place(zone.dataset.z,d,i);});
});
const flist=$('[data-id=fieldList]');
flist.addEventListener('dragover',e=>{if(drag&&drag.from){e.preventDefault();flist.style.background='var(--danger-soft)';}});
flist.addEventListener('dragleave',()=>{flist.style.background='';});
flist.addEventListener('drop',e=>{flist.style.background='';if(drag&&drag.from){e.preventDefault();e.stopPropagation();const d=drag;drag=null;removeItem(d.from,d.idx);}});
ROOT.addEventListener('dragend',()=>{drag=null;clearIns();flist.style.background='';});
const ROOTCLICK=e=>{
  const hqb=e.target.closest('[data-help]');if(hqb){e.preventDefault();openHelp(hqb.dataset.help);return;}
  if(e.target.closest('[data-id=pop]'))return;
  const x=e.target.closest('[data-x]');const ce=e.target.closest('.chip');const fe=e.target.closest('.fld');
  const ff=e.target.closest('[data-ff]');if(ff&&fe){openFilter(fe.dataset.f);return;}
  if(x&&ce){removeItem(ce.dataset.z,+ce.dataset.i);return;}
  if(ce){chipMenu(ce.dataset.z,+ce.dataset.i,ce);return;}
  if(fe){fieldMenu(fe.dataset.f,fe);}
};
ROOT.addEventListener('click',ROOTCLICK);LAYER.addEventListener('click',ROOTCLICK);
$('[data-id=fSearch]').addEventListener('input',renderFields);
// dosya bırakma
let dragDepth=0;
const isFileDrag=e=>!drag&&e.dataTransfer&&[...e.dataTransfer.types].includes('Files');
ROOT.addEventListener('dragenter',e=>{if(isFileDrag(e)){dragDepth++;$('[data-id=dropOv]').hidden=false;}});
ROOT.addEventListener('dragleave',e=>{if(isFileDrag(e)&&--dragDepth<=0){dragDepth=0;$('[data-id=dropOv]').hidden=true;}});
ROOT.addEventListener('dragover',e=>{if(isFileDrag(e))e.preventDefault();});
ROOT.addEventListener('drop',e=>{if(!isFileDrag(e))return;e.preventDefault();dragDepth=0;$('[data-id=dropOv]').hidden=true;const f=e.dataTransfer.files[0];if(f)loadFile(f,true);});

/* ============================== Araç çubuğu ============================== */
$('[data-id=views]').addEventListener('click',e=>{const b=e.target.closest('button');if(!b)return;S.view=b.dataset.v;renderToolbar();renderMain();});
$$('[data-o]').forEach(el=>el.addEventListener('change',()=>{const k=el.dataset.o;
  if(k==='chart')S.chart=el.value;else if(el.type==='checkbox')S.opts[k]=el.checked;else S.opts[k]=+el.value;renderMain();}));
$('[data-id=bSwap]').onclick=()=>{[S.rows,S.cols]=[S.cols,S.rows];S.collapsed.clear();render();};
$('[data-id=bClear]').onclick=resetView;
$('[data-id=out]').addEventListener('click',e=>{
  if(e.target.closest('.pano')){panoClick(e);return;}
  const card=e.target.closest('[data-open]');if(card){if(card.dataset.open==='sample'){sampleData();}else openSource(card.dataset.open);return;}
  const tg=e.target.closest('.tg');
  if(tg&&LASTP&&LASTP.P&&tg.dataset.tg!=null){const id=LASTP.P.tgIds[+tg.dataset.tg];
    if(S.collapsed.has(id))S.collapsed.delete(id);else S.collapsed.add(id);renderMain();return;}
  const td=e.target.closest('td[data-r]');if(td)drill(+td.dataset.r,+td.dataset.c);
});
let rT,lastW=0;const RO=new ResizeObserver(()=>{const w=ROOT.clientWidth;ROOT.classList.toggle('pvs-narrow',w>0&&w<900);if(Math.abs(w-lastW)<4)return;lastW=w;clearTimeout(rT);rT=setTimeout(()=>{if((S.view==='chart'||S.view==='pano')&&S.data.length)renderMain();},150);});RO.observe(ROOT);

/* ============================== Modal ============================== */
function openModal(title,html,size){$('[data-id=mTitle]').textContent=title;
  const mb=$('[data-id=mBody]'),nb=mb.cloneNode(false);mb.replaceWith(nb);nb.innerHTML=html;
  $('[data-id=mbox]').classList.toggle('wide',size===true||size==='wide');$('[data-id=mbox]').classList.toggle('sm',size==='sm');
  $('[data-id=modal]').hidden=false;closePop();}
function closeModal(){$('[data-id=modal]').hidden=true;}
$('[data-id=modal]').addEventListener('click',e=>{if(e.target.dataset.id==='modal'||e.target.closest('[data-close]'))closeModal();});
function srcMsg(m,err){const el=$('[data-id=srcMsg]');if(el){el.textContent=m;el.className='msg'+(err?' err':' ok');}}

function openSource(tab='file'){
  let api={};try{api=JSON.parse(localStorage.getItem(KEY+'.api')||'{}');}catch(e){}
  openModal('Veri Kaynağı',`
    <div class="tabs" data-id="srcTabs"><button data-t="file">Dosya</button><button data-t="paste">Yapıştır</button><button data-t="api">Web / API</button><button data-t="sample">Örnek Veri</button><span style="flex:1"></span><span style="align-self:center">${hq('kaynak','Veri kaynakları')}</span></div>
    <div data-p="file">
      <label class="dz"><input type="file" data-id="fileIn" accept=".xlsx,.xlsm,.xltx,.csv,.tsv,.txt,.json,.xls"><b>Dosya seçin veya buraya sürükleyin</b>Excel (.xlsx), CSV, TSV, TXT, JSON</label>
      <label style="display:inline-flex;gap:6px;align-items:center;margin-top:10px"><input type="checkbox" data-id="hdr" checked> İlk satır alan adlarını içeriyor</label>
      <div data-id="sheetPick"></div>
      <div class="small" style="margin-top:10px">Ayırıcı (virgül, noktalı virgül, sekme, |) ve karakter kodlaması (UTF-8 / Windows-1254) otomatik algılanır. Sayılarda Türkçe biçim (1.234,56) desteklenir.</div>
    </div>
    <div data-p="paste" hidden>
      <textarea class="inp" data-id="pasteTa" placeholder="Excel'den kopyaladığınız hücreleri (başlık satırıyla birlikte) veya CSV / JSON metni buraya yapıştırın"></textarea>
      <label style="display:inline-flex;gap:6px;align-items:center;margin:8px 0"><input type="checkbox" data-id="hdr2" checked> İlk satır alan adlarını içeriyor</label>
      <div><button class="btn pri" data-id="pasteGo">Yükle</button></div>
    </div>
    <div data-p="api" hidden>
      <span class="fl">Adres (URL)</span><input class="inp" data-id="apiUrl" placeholder="https://sunucu/api/rapor/satislar" value="${esc(api.url||'')}">
      <div style="display:grid;grid-template-columns:120px 1fr;gap:10px">
        <div><span class="fl">Yöntem</span><select class="inp" data-id="apiMethod"><option>GET</option><option${api.method==='POST'?' selected':''}>POST</option></select></div>
        <div><span class="fl">JSON yolu (isteğe bağlı)</span><input class="inp" data-id="apiPath" placeholder="ör. value veya data.items" value="${esc(api.p||'')}"></div>
      </div>
      <span class="fl">İstek başlıkları (her satıra bir tane)</span><textarea class="inp" data-id="apiHdr" style="min-height:64px" placeholder="Authorization: Bearer …">${esc(api.h||'')}</textarea>
      <span class="fl">İstek gövdesi (POST için)</span><textarea class="inp" data-id="apiBody" style="min-height:54px">${esc(api.b||'')}</textarea>
      <div style="margin-top:10px"><button class="btn pri" data-id="apiGo">Verileri getir</button></div>
      <div class="small" style="margin-top:10px">JSON dizisi (ör. <code>[{"alan":değer}, …]</code>), OData (<code>{"value":[…]}</code>) veya CSV döndüren her servis kullanılabilir. Veritabanı görünümlerini (ör. Oracle view) kendi ağınızdaki bir servis üzerinden JSON olarak yayınlayarak bağlayabilirsiniz. Servis farklı bir adresteyse bu sayfaya CORS izni vermelidir.</div>
    </div>
    <div data-p="sample" hidden>
      <p>2024–2025 yıllarına ait 2.600 satırlık kurgusal satış verisi: Tarih, Bölge, Şehir, Kanal, Kategori, Ürün, Satış Temsilcisi, Adet, Birim Fiyat, Tutar, Kâr.</p>
      <button class="btn pri" data-id="sampleGo">Örnek veriyi yükle</button>
    </div>
    <div data-id="srcMsg" class="msg"></div>`);
  const tabs=$('[data-id=srcTabs]');
  const sel=t=>{$$('button',tabs).forEach(b=>b.classList.toggle('on',b.dataset.t===t));$$('[data-p]',$('[data-id=mBody]')).forEach(p=>p.hidden=p.dataset.p!==t);};
  tabs.onclick=e=>{const b=e.target.closest('button[data-t]');if(b)sel(b.dataset.t);};sel(tab);
  $('[data-id=fileIn]').onchange=e=>{const f=e.target.files[0];if(f)loadFile(f,$('[data-id=hdr]').checked);};
  $('[data-id=pasteGo]').onclick=()=>{try{loadText('Yapıştırılan veri',$('[data-id=pasteTa]').value,$('[data-id=hdr2]').checked);}catch(e){srcMsg(e.message,true);}};
  $('[data-id=apiGo]').onclick=loadApi;
  $('[data-id=sampleGo]').onclick=sampleData;
}

/* ============================== Pano (dashboard) ============================== */
const LS_PANO=KEY+'.panolar.v1';
const DB={list:[],cur:null,loaded:false,edit:false,cross:null,timer:0,drag:null};
let DSTORE={load(){try{return JSON.parse(localStorage.getItem(LS_PANO)||'null');}catch(e){return null;}},
  save(o){localStorage.setItem(LS_PANO,JSON.stringify(o));}};
const uid=()=>Math.random().toString(36).slice(2,9);
const clone=o=>JSON.parse(JSON.stringify(o));
const curPano=()=>DB.list.find(p=>p.id===DB.cur)||DB.list[0]||null;
async function loadPanos(){if(DB.loaded)return;DB.loaded=true;let o=null;try{o=await DSTORE.load();}catch(e){toast('Panolar okunamadı: '+(e.message||e),4000);}
  if(o&&Array.isArray(o.list)){DB.list=o.list;DB.cur=o.cur||(o.list[0]&&o.list[0].id);}}
function savePanos(){clearTimeout(DB.timer);DB.timer=setTimeout(async()=>{try{await DSTORE.save({list:DB.list,cur:DB.cur});}catch(e){toast('Pano kaydedilemedi: '+(e.message||e),4500);}
  fire('dashboardChange',{list:clone(DB.list),cur:DB.cur});},250);}
function newPano(name){const p={id:uid(),name:name||('Pano '+(DB.list.length+1)),widgets:[],slicers:[],sf:{},usePivot:false};DB.list.push(p);DB.cur=p.id;DB.cross=null;savePanos();return p;}
const ICON={
  edit:'<svg width="14" height="14" viewBox="0 0 16 16"><path d="M11.5 2.5l2 2L6 12H4v-2z" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linejoin="round"/></svg>',
  copy:'<svg width="14" height="14" viewBox="0 0 16 16"><rect x="5" y="5" width="8.5" height="8.5" rx="1.5" fill="none" stroke="currentColor" stroke-width="1.4"/><path d="M3 10.5V3.8C3 3.3 3.3 3 3.8 3h6.7" fill="none" stroke="currentColor" stroke-width="1.4"/></svg>',
  pivot:'<svg width="14" height="14" viewBox="0 0 16 16"><rect x="2" y="2.5" width="12" height="11" rx="1.5" fill="none" stroke="currentColor" stroke-width="1.4"/><path d="M2 6h12M6 6v7.5" stroke="currentColor" stroke-width="1.4"/></svg>',
  del:'<svg width="14" height="14" viewBox="0 0 16 16"><path d="M3 4.5h10M6.5 4.5V3h3v1.5M4.5 4.5l.6 8.5h5.8l.6-8.5" fill="none" stroke="currentColor" stroke-width="1.4" stroke-linejoin="round"/></svg>'};
const CT_ICON={bar:'<path d="M3 13V7M7 13V3M11 13V9" stroke-width="2.4"/>',stack:'<path d="M4 13V8M4 8V5M9 13V9M9 9V4M14 13V10" stroke-width="2.4"/>',stack100:'<path d="M4 13V3M9 13V3M14 13V3" stroke-width="2.4"/><path d="M2 8h14" stroke-width="1"/>',
  hbar:'<path d="M2 4h9M2 8h12M2 12h6" stroke-width="2.4"/>',line:'<path d="M2 12l4-5 3 3 5-7" stroke-width="1.8" fill="none"/>',area:'<path d="M2 13V10l4-4 3 2 5-5v10z" stroke-width="1.2" fill-opacity=".35"/>',
  barline:'<path d="M3 13V8M8 13V6M13 13V9" stroke-width="2.4"/><path d="M2 6l5-3 6 2" stroke-width="1.5" fill="none"/>',pie:'<circle cx="8" cy="8" r="5.5" stroke-width="1.6" fill="none"/><path d="M8 8V2.5M8 8l4.5 3" stroke-width="1.6"/>',
  donut:'<circle cx="8" cy="8" r="5.2" stroke-width="3" fill="none"/>',treemap:'<rect x="2" y="2.5" width="7" height="11" stroke-width="1.4" fill="none"/><rect x="9" y="2.5" width="5" height="6" stroke-width="1.4" fill="none"/><rect x="9" y="8.5" width="5" height="5" stroke-width="1.4" fill="none"/>',
  heatmap:'<rect x="2" y="2" width="5" height="5" fill-opacity=".9"/><rect x="9" y="2" width="5" height="5" fill-opacity=".35"/><rect x="2" y="9" width="5" height="5" fill-opacity=".5"/><rect x="9" y="9" width="5" height="5" fill-opacity=".8"/>'};
const CT_NAME={bar:'Sütun',stack:'Yığılmış',stack100:'%100 yığılmış',hbar:'Çubuk',line:'Çizgi',area:'Alan',barline:'Sütun+çizgi',pie:'Pasta',donut:'Halka',treemap:'Ağaç haritası',heatmap:'Isı haritası'};
const ctIcon=t=>`<svg width="22" height="16" viewBox="0 0 16 16" stroke="currentColor" fill="currentColor" stroke-linecap="round">${CT_ICON[t]||''}</svg>`;
function withState(over,fn){const keys=Object.keys(over),old={};keys.forEach(k=>{old[k]=S[k];S[k]=over[k];});try{return fn();}finally{keys.forEach(k=>{S[k]=old[k];});}}
function withPivot(L,rows,x,fn){x=x||{};L=L||{};
  return withState({data:rows,rows:(L.rows||[]).map(i=>({sort:'asc',...i})),cols:(L.cols||[]).map(i=>({sort:'asc',...i})),vals:(L.vals||[]).map(v=>({show:'v',...v})),filters:L.filters||{},
    collapsed:new Set(),hidden:new Set(x.hidden||[]),cf:x.cf||[],opts:{...S.opts,max:+L.max||12,sub:!!x.sub,tot:x.tot!=null?x.tot:true,heat:!!x.heat,dec:x.dec!=null?x.dec:S.opts.dec,lbl:false}},()=>fn(compute()));}
function widgetFields(w){const L=w.L||{};const a=[...(L.rows||[]),...(L.cols||[]),...(L.vals||[])].map(x=>x.f);if(w.type==='kpi'&&w.K){a.push(w.K.f||COUNT_F);if(w.K.dateF)a.push(w.K.dateF);}
  return a.concat(Object.keys(L.filters||{}));}
const missingOf=w=>w.type==='text'?[]:[...new Set(widgetFields(w).filter(f=>f&&!fieldOf(f)))];
function autoTitle(w){const L=w.L||{};
  if(w.type==='text')return '';
  if(w.type==='kpi'){const K=w.K||{};return valName({f:K.f||COUNT_F,agg:K.agg||(K.f?'sum':'count'),show:'v'});}
  const v=(L.vals&&L.vals.length?L.vals:[{f:COUNT_F,agg:'count',show:'v'}]).map(x=>valName({show:'v',...x})).join(', ');
  const r=(L.rows||[]).map(x=>x.f);const c=(L.cols||[]).map(x=>x.f);
  return v+(r.length?' — '+r.join(' / '):'')+(c.length?' × '+c.join(' / '):'');}
/* --- veri: pivot filtreleri, dilimleyiciler, çapraz filtre --- */
function crossPred(cr){const its=cr.items.map(it=>({...it,fd:fieldOf(it.f)}));if(its.some(x=>!x.fd))return()=>true;return row=>its.every((it,l)=>dimKey(it,row)===cr.parts[l]);}
function panoData(p){
  const preds=[];if(p.usePivot)preds.push(compileFilters());
  const sf={};for(const k in p.sf||{})if(fieldOf(k)&&(p.slicers||[]).includes(k))sf[k]=p.sf[k];
  if(Object.keys(sf).length)preds.push(withState({filters:sf},()=>compileFilters()));
  const base=preds.length?S.data.filter(r=>preds.every(f=>f(r))):S.data;
  const cr=DB.cross&&DB.cross.pid===p.id?DB.cross:null;
  return{base,cross:cr?base.filter(crossPred(cr)):base,cr};
}
/* --- bileşen çizimi --- */
function drawWidgetBody(w,body,rows,inter){
  const miss=missingOf(w);
  if(miss.length){body.innerHTML=`<div class="pw-msg">Bu veride bulunmayan alan: ${esc(miss.join(', '))}<br>Bileşeni düzenleyin veya uygun veriyi yükleyin.</div>`;return;}
  const W=Math.max(120,Math.floor(body.clientWidth-20)),H=Math.max(60,Math.floor(body.clientHeight-14));
  const D=w.D||{};
  if(w.type==='text'){const X=w.X||{};const sz={sm:12.5,md:14.5,lg:19,xl:26}[X.size||'md'];
    body.innerHTML=`<div class="pw-text" style="font-size:${sz}px;text-align:${X.align==='center'?'center':'left'}">${esc(X.body||'').replace(/\*\*(.+?)\*\*/g,'<b>$1</b>')}</div>`;return;}
  if(w.type==='table'){const T=w.T||{};
    const html=withPivot(w.L,rows,{heat:!!T.heat,cf:T.cf||[],tot:T.tot!==false,dec:D.dec!=null&&D.dec!==''?+D.dec:undefined},P=>tableHTML(P,+T.limit||300).html);
    body.classList.add('scroll');body.innerHTML=html;return;}
  if(w.type==='kpi'){body.innerHTML=drawKpi(w,rows,W,H);return;}
  let sel=null;
  const res=withPivot(w.L,rows,{hidden:w.hidden,dec:D.dec!=null&&D.dec!==''?+D.dec:undefined},P=>{const cd=chartData(P);
    if(inter&&DB.cross&&DB.cross.wid===w.id){sel=cd.cats.findIndex(c=>c.parts&&c.parts.join(SEP)===DB.cross.parts.join(SEP));if(sel<0)sel=null;}
    return{cd,r:drawChart(cd,W,{H,D,chart:(w.L&&w.L.chart)||'bar',noTitle:true,sel,hidden:new Set(w.hidden||[])})};});
  body.innerHTML=res.r.svg;
  bindChart(body.querySelector('svg'),res.r.tips,{
    onLegend:inter?nm=>{const h=new Set(w.hidden||[]);h.has(nm)?h.delete(nm):h.add(nm);w.hidden=[...h];savePanos();renderMain();}:null,
    onCat:inter&&!DB.edit?ci=>crossToggle(w,res.cd,ci):null});
}
function drawKpi(w,rows,W,H){
  const K=w.K||{},D=w.D||{},C=CH(),F=mkFmt(D);const v={f:K.f||COUNT_F,agg:K.agg||(K.f?'sum':'count'),show:'v'};
  const total=withPivot({rows:[],cols:[],vals:[v]},rows,{},P=>P.val('0|','',0));
  let ser=null;
  if(K.dateF&&fieldOf(K.dateF))ser=withPivot({rows:[{f:K.dateF,grp:K.grain||'ym',sort:'asc'}],cols:[],vals:[v],max:100000},rows,{},P=>P.dataRows.filter(r=>r.parts[0]!==BLANK).map(r=>({label:labelOf(P.rowsI[0],r.parts[0]),v:P.val(r.rid,'',0)})));
  let main=total,cap='';
  if(K.show==='last'&&ser&&ser.length){main=ser[ser.length-1].v;cap=ser[ser.length-1].label;}
  const acc=/^#[0-9a-f]{6}$/i.test(D.color||'')?D.color:palette(D)[0];
  const good=THEME==='koyu'?'#3ccfa9':'#0a8a3a',bad=THEME==='koyu'?'#f0626a':'#d9363e';
  const big=Math.max(20,Math.min(46,H*0.36,W/Math.max(4,String(F.val(main,{v})).length*0.62)));
  let y=Math.min(H*0.42,big+8);let out=`<text x="2" y="${y.toFixed(0)}" font-size="${big.toFixed(0)}" font-weight="700" fill="${C.text}">${esc(main==null?'—':F.val(main,{v}))}</text>`;
  let line2='';
  if(K.cmp==='prev'&&ser&&ser.length>1){const a=ser[ser.length-1].v,b=ser[ser.length-2].v;
    if(a!=null&&b){const d=(a-b)/Math.abs(b);const up=d>=0;const ok=K.good==='down'?!up:up;
      line2=`<tspan fill="${ok?good:bad}" font-weight="700">${up?'▲':'▼'} ${pctF.format(Math.abs(d))}</tspan><tspan fill="${C.axis}"> ${esc(ser[ser.length-1].label)} / ${esc(ser[ser.length-2].label)}</tspan>`;}}
  else if(cap)line2=`<tspan fill="${C.axis}">${esc(cap)}</tspan>`;
  if(line2){y+=20;out+=`<text x="2" y="${y.toFixed(0)}" font-size="12">${line2}</text>`;}
  if(K.cmp==='target'&&K.target!==''&&K.target!=null&&isFinite(+K.target)&&+K.target!==0&&main!=null){
    const t=+K.target,r=main/t,ok=K.good==='down'?r<=1:r>=1;y+=16;const bw=W-4;
    out+=`<rect x="2" y="${y}" width="${bw}" height="8" rx="4" fill="${C.grid}"/><rect x="2" y="${y}" width="${(bw*Math.max(0,Math.min(1,r))).toFixed(1)}" height="8" rx="4" fill="${ok?good:acc}"/>`;
    y+=22;out+=`<text x="2" y="${y}" font-size="11.5" fill="${C.axis}">Hedef ${esc(F.short(t,false))} · <tspan font-weight="700" fill="${ok?good:C.label}">${pct0.format(r)}</tspan>${ok?' ✓':''}</text>`;}
  const spH=H-y-8;
  if(ser&&ser.length>1&&spH>=26&&K.spark!==false){
    const vals=ser.map(x=>x.v??0);let mn=Math.min(...vals),mx=Math.max(...vals);if(mx===mn){mx=mn+1;}
    const x0=2,x1=W-4,y0=H-4,y1=H-4-spH+6;const X=i=>x0+(x1-x0)*i/(vals.length-1),Y=v=>y0-(v-mn)/(mx-mn)*(y0-y1);
    const pts=vals.map((v,i)=>[X(i),Y(v)]);const d=linePath(pts,true);
    out+=`<path d="${d}L${x1},${y0}L${x0},${y0}Z" fill="${acc}" fill-opacity=".14"/><path d="${d}" fill="none" stroke="${acc}" stroke-width="2"/><circle cx="${pts[pts.length-1][0].toFixed(1)}" cy="${pts[pts.length-1][1].toFixed(1)}" r="3.5" fill="${acc}" stroke="${C.bg}" stroke-width="1.5"/>`;
    out+=`<title>${esc(ser.slice(-12).map(x=>x.label+': '+F.short(x.v??0,false)).join('\n'))}</title>`;}
  return `<svg xmlns="http://www.w3.org/2000/svg" width="${W}" height="${H}" viewBox="0 0 ${W} ${H}" font-family="Segoe UI, Roboto, Arial, sans-serif"><rect width="100%" height="100%" fill="${C.bg}"/>${out}</svg>`;
}
function crossToggle(w,cd,ci){const c=cd.cats[ci];if(!c||!c.parts)return;const p=curPano();
  if(DB.cross&&DB.cross.wid===w.id&&DB.cross.parts.join(SEP)===c.parts.join(SEP))DB.cross=null;
  else{const src=(c.src==='cols'?w.L.cols:w.L.rows)||[];DB.cross={pid:p.id,wid:w.id,items:src.slice(0,c.parts.length).map(x=>({f:x.f,grp:x.grp})),parts:c.parts,label:c.label,title:w.title||autoTitle(w)};}
  renderMain();}
/* --- pano ekranı --- */
function slicerLabel(p,f){const fl=(p.sf||{})[f];const fd=fieldOf(f);if(!fl||!fd)return 'Tümü';
  if(fl.mode==='list'&&Array.isArray(fl.in)){const v=fl.in.map(x=>{const k=listKey(fd,x);return k===BLANK?'(Boş)':fd.type==='date'?fmtDate(+k,false):fd.type==='number'?nf(0,4).format(+k):x;});return v.length>2?v.slice(0,2).join(', ')+' +'+(v.length-2):v.join(', ');}
  if(fl.mode==='cond'){const dv=x=>fd.type==='date'?(parseDate(String(x))!=null?fmtDate(parseDate(String(x)),false):x):x;return (fl.v?dv(fl.v):'…')+' – '+(fl.v2?dv(fl.v2):'…');}
  return 'Tümü';}
function renderPano(out){
  if(!DB.loaded){out.innerHTML='<div class="hint">Panolar yükleniyor…</div>';loadPanos().then(()=>{if(S.view==='pano')renderMain();});return;}
  const p=curPano();
  if(!p){out.innerHTML=`<div class="pano"><div class="hint"><b>Henüz pano yok</b> ${hq('pano','Panolar')}<br><br>Pano; bu veriden oluşturulan grafikleri, KPI kartlarını, tabloları ve notları tek sayfada bir araya getirir. Bileşenler sürüklenip boyutlandırılabilir, dilimleyicilerle tüm pano birlikte süzülür.<br><br>
    <button class="btn pri" data-pa="auto">✦ Veriden otomatik pano oluştur</button> <button class="btn" data-pa="blank">Boş pano</button></div></div>`;
    $('[data-id=status]').textContent=`${fmtInt(S.data.length)} kayıt`;return;}
  DB.cur=p.id;p.slicers=p.slicers||[];p.sf=p.sf||{};
  const {base,cross,cr}=panoData(p);
  const narrow=out.clientWidth<760;
  const slc=p.slicers.filter(f=>fieldOf(f)).map(f=>{const on=!!(p.sf[f]&&(p.sf[f].mode==='cond'||(p.sf[f].in&&p.sf[f].in.length)));
    return `<button class="slc${on?' on':''}" data-slc="${esc(f)}" title="${esc(f)} dilimleyicisi">${FUNNEL}<b>${esc(f)}</b><span>${esc(slicerLabel(p,f))}</span> ▾</button>`;}).join('');
  const crs=cr?`<button class="slc on cross" data-pa="xclear" title="Çapraz filtreyi kaldır">Seçim: <b>${esc(cr.label)}</b> <span>(${esc(trunc(cr.title||'',30))})</span> ×</button>`:'';
  const wid=w=>{const ws=narrow?12:Math.max(2,Math.min(12,w.w||6)),hs=Math.max(2,Math.min(12,w.h||4));const title=w.title||autoTitle(w);
    return `<div class="pw" data-w="${w.id}" style="grid-column:span ${ws};grid-row:span ${hs}">
      <div class="pwh"${DB.edit?' draggable="true"':''}><span class="pwt" title="${esc(title)}">${esc(title)}</span><span class="pwa">
        ${w.type!=='text'?`<button data-wa="pivot" title="Pivotta aç">${ICON.pivot}</button>`:''}<button data-wa="edit" title="Düzenle">${ICON.edit}</button>${DB.edit?`<button data-wa="copy" title="Çoğalt">${ICON.copy}</button><button data-wa="del" class="del" title="Sil">${ICON.del}</button>`:''}</span></div>
      ${w.D&&w.D.subtitle?`<div class="pws">${esc(w.D.subtitle)}</div>`:''}<div class="pwb"></div><div class="prs" title="Boyutlandırmak için sürükleyin"></div></div>`;};
  out.innerHTML=`<div class="pano">
    <div class="pbar">
      <select class="inp" data-pp="sel" title="Pano seçin">${DB.list.map(x=>`<option value="${x.id}"${x.id===p.id?' selected':''}>${esc(x.name)}</option>`).join('')}<option value="__new">＋ Yeni pano…</option></select>
      <button class="btn sm" data-pa="menu" title="Pano işlemleri">Pano ▾</button>${hq('pano','Panolar')}
      <span style="flex:1"></span>
      <label title="Pivot görünümünde uyguladığınız filtreler panoya da uygulansın"><input type="checkbox" data-pp="usePivot"${p.usePivot?' checked':''}> Pivot filtrelerini uygula</label>
      <button class="btn sm" data-pa="slicers" title="Tüm panoyu süzen alanları seçin">Dilimleyiciler ▾</button>
      <button class="btn sm" data-pa="add">＋ Bileşen ▾</button>
      <button class="btn sm${DB.edit?' on':''}" data-pa="edit" title="Bileşenleri taşıma, boyutlandırma ve silme">${DB.edit?'✓ Düzenlemeyi bitir':'Düzenle'}</button>
      <button class="btn sm" data-pa="png" title="Panoyu resim olarak indir">PNG</button>
    </div>
    <div class="pslc">${slc}${crs}${!slc&&!crs?`<span class="small">${p.widgets.length?'Dilimleyici eklemek için <b>Dilimleyiciler</b> menüsünü kullanın. Bir grafikte bir sütuna veya dilime tıklayarak diğer bileşenleri o değere göre süzebilirsiniz.':''}</span>`:''}</div>
    <div class="pgrid${DB.edit?' edit':''}">${p.widgets.map(wid).join('')}${DB.edit||!p.widgets.length?'<button class="padd" data-pa="add">＋ Bileşen ekle</button>':''}</div></div>`;
  $$('.pw',out).forEach(el=>{const w=p.widgets.find(x=>x.id===el.dataset.w);if(!w)return;
    try{drawWidgetBody(w,$('.pwb',el),cr&&cr.wid!==w.id?cross:base,true);}catch(e){$('.pwb',el).innerHTML=`<div class="pw-msg">Çizilemedi: ${esc(e.message)}</div>`;console.error(e);}});
  $('[data-pp=sel]',out).onchange=e=>{const v=e.target.value;if(v==='__new'){e.target.value=p.id;askName('Yeni pano','Pano '+(DB.list.length+1),n=>{newPano(n);renderMain();});return;}DB.cur=v;DB.cross=null;savePanos();renderMain();};
  $('[data-pp=usePivot]',out).onchange=e=>{p.usePivot=e.target.checked;savePanos();renderMain();};
  bindPanoDnD(out,p);
  $('[data-id=status]').textContent=`Pano: ${p.name} · ${p.widgets.length} bileşen · ${fmtInt(cross.length)} / ${fmtInt(S.data.length)} kayıt`+(cr?' · çapraz filtre etkin':'');
}
function askName(title,val,cb){
  openModal(title,`<span class="fl">Ad</span><input class="inp" data-id="pName" value="${esc(val||'')}"><div class="frow" style="justify-content:flex-end;margin-top:14px"><button class="btn" data-close>İptal</button><button class="btn pri" data-id="pOk">Tamam</button></div>`,'sm');
  const go=()=>{const n=$('[data-id=pName]').value.trim();if(!n)return;closeModal();cb(n);};$('[data-id=pOk]').onclick=go;$('[data-id=pName]').addEventListener('keydown',e=>{if(e.key==='Enter')go();});setTimeout(()=>{$('[data-id=pName]').focus();$('[data-id=pName]').select();},30);}
function panoClick(e){
  const p=curPano();const a=e.target.closest('[data-pa]');
  if(a){const act=a.dataset.pa;
    if(act==='auto'){const q=p||newPano('Genel Bakış');q.widgets=autoWidgets();savePanos();renderMain();toast('Veriden otomatik pano oluşturuldu. Bileşenleri Düzenle ile değiştirebilirsiniz.',3500);}
    else if(act==='blank'){newPano();DB.edit=true;renderMain();}
    else if(act==='edit'){DB.edit=!DB.edit;DB.cross=null;renderMain();}
    else if(act==='xclear'){DB.cross=null;renderMain();}
    else if(act==='png')exportPanoPNG();
    else if(act==='add')openPop(a,`<div class="pl">Bileşen ekle</div>`+pi('chart','Grafik')+pi('kpi','KPI kartı')+pi('table','Tablo')+pi('text','Metin / not'),t=>{closePop();openWidgetEditor(null,t);});
    else if(act==='slicers')slicerMenu(a,p);
    else if(act==='menu')openPop(a,`<div class="pl">${esc(p.name)}</div>`+pi('ren','Yeniden adlandır…')+pi('dup','Çoğalt')+pi('auto','Otomatik bileşenleri ekle')+'<hr>'+pi('exp','Panoyu dosyaya aktar (.json)')+pi('imp','Dosyadan pano yükle…')+'<hr>'+pi('del','Panoyu sil',false,'danger'),k=>{closePop();
      if(k==='ren')askName('Panoyu yeniden adlandır',p.name,n=>{p.name=n;savePanos();renderMain();});
      else if(k==='dup'){const q=clone(p);q.id=uid();q.name=p.name+' (kopya)';q.widgets.forEach(w=>w.id=uid());DB.list.push(q);DB.cur=q.id;savePanos();renderMain();}
      else if(k==='auto'){p.widgets.push(...autoWidgets());savePanos();renderMain();}
      else if(k==='exp')dl(new Blob([JSON.stringify(p,null,1)],{type:'application/json'}),safeName(p.name)+'.pano.json');
      else if(k==='imp'){const i=document.createElement('input');i.type='file';i.accept='.json';i.onchange=async()=>{try{const q=JSON.parse(await i.files[0].text());if(!Array.isArray(q.widgets))throw 0;q.id=uid();q.widgets.forEach(w=>w.id=w.id||uid());DB.list.push(q);DB.cur=q.id;savePanos();renderMain();toast(`"${q.name}" yüklendi.`);}catch(er){toast('Geçerli bir pano dosyası değil.');}};i.click();}
      else if(k==='del'){const i=DB.list.indexOf(p);DB.list.splice(i,1);DB.cur=DB.list[0]&&DB.list[0].id;DB.cross=null;savePanos();renderMain();toast(`"${p.name}" silindi.`);}});
    return;}
  const sb=e.target.closest('[data-slc]');if(sb){slicerPop(sb,p,sb.dataset.slc);return;}
  const wa=e.target.closest('[data-wa]');
  if(wa){const el=wa.closest('.pw');const w=p.widgets.find(x=>x.id===el.dataset.w);if(!w)return;const act=wa.dataset.wa;
    if(act==='edit')openWidgetEditor(w);
    else if(act==='copy'){const c=clone(w);c.id=uid();p.widgets.splice(p.widgets.indexOf(w)+1,0,c);savePanos();renderMain();}
    else if(act==='del'){p.widgets.splice(p.widgets.indexOf(w),1);if(DB.cross&&DB.cross.wid===w.id)DB.cross=null;savePanos();renderMain();toast('Bileşen silindi.');}
    else if(act==='pivot')openInPivot(w);
    return;}
}
function openInPivot(w){
  if(w.type==='kpi'){const K=w.K||{};S.rows=K.dateF?[{f:K.dateF,grp:K.grain||'ym',sort:'asc'}]:[];S.cols=[];S.vals=[{f:K.f||COUNT_F,agg:K.agg||(K.f?'sum':'count'),show:'v'}];S.view=K.dateF?'chart':'table';S.chart='line';}
  else{const L=clone(w.L||{});S.rows=L.rows||[];S.cols=L.cols||[];S.vals=L.vals||[];S.view=w.type==='table'?'table':'chart';S.chart=L.chart||'bar';S.design=clone(w.D||{});S.hidden=new Set(w.hidden||[]);S.cf=clone((w.T&&w.T.cf)||[]);}
  S.filters=clone((w.L&&w.L.filters)||{});S.collapsed.clear();S.curView=null;cleanupLayout();render();toast('Bileşen pivotta açıldı.');}
/* --- dilimleyiciler --- */
function slicerMenu(anchor,p){
  const cand=S.fields.filter(f=>f.type!=='number'||distinctCount(f,61)<=60);
  openPop(anchor,`<div class="pl" style="display:flex;align-items:center;gap:6px">Dilimleyici alanları ${hq('pano','Panolar')}</div>`+cand.map(f=>pi('f:'+f.name,`<span class="ft t-${f.type}">${TYPE_TAG[f.type]}</span> ${esc(f.name)}`,p.slicers.includes(f.name))).join(''),k=>{
    const f=k.slice(2);if(p.slicers.includes(f)){p.slicers=p.slicers.filter(x=>x!==f);delete p.sf[f];}else p.slicers.push(f);savePanos();closePop();renderMain();});
}
function distinctCount(f,cap){const s=new Set();for(const r of S.data){s.add(r[f.i]);if(s.size>=cap)break;}return s.size;}
function slicerPop(anchor,p,f){
  const fd=fieldOf(f);if(!fd)return;const cur=p.sf[f];
  if(fd.type==='date'||(fd.type==='number'&&distinctCount(fd,61)>60)){
    const isD=fd.type==='date';let mx=-Infinity,mn=Infinity;for(const r of S.data){const v=r[fd.i];if(v!=null){if(v>mx)mx=v;if(v<mn)mn=v;}}
    const iso=t=>new Date(t).toISOString().slice(0,10);const y=isD&&isFinite(mx)?new Date(mx).getUTCFullYear():0;
    const pre=isD?[['Son yıl ('+y+')',`${y}-01-01`,`${y}-12-31`],['Önceki yıl ('+(y-1)+')',`${y-1}-01-01`,`${y-1}-12-31`],['Son 3 ay',iso(Date.UTC(new Date(mx).getUTCFullYear(),new Date(mx).getUTCMonth()-2,1)),iso(mx)],['Son 12 ay',iso(Date.UTC(new Date(mx).getUTCFullYear(),new Date(mx).getUTCMonth()-11,1)),iso(mx)]]:[];
    openPop(anchor,`<div class="slcpop"><div class="ph">${esc(f)}</div>
      <div class="small" style="margin-bottom:6px">Verideki aralık: ${isD?fmtDate(mn,false)+' – '+fmtDate(mx,false):nf(0,4).format(mn)+' – '+nf(0,4).format(mx)}</div>
      ${pre.length?`<div class="preset">${pre.map((q,i)=>`<button data-act="pre:${i}">${esc(q[0])}</button>`).join('')}</div>`:''}
      <div class="frow"><input class="inp" data-id="sMin" type="${isD?'date':'text'}" placeholder="En az" value="${esc(cur&&cur.v||'')}"><span class="small">–</span><input class="inp" data-id="sMax" type="${isD?'date':'text'}" placeholder="En çok" value="${esc(cur&&cur.v2||'')}"></div>
      <div class="frow" style="justify-content:space-between;margin-top:8px"><button class="btn sm" data-act="clr">Tümü</button><button class="btn pri sm" data-act="ok">Uygula</button></div></div>`,act=>{
      if(act.startsWith('pre:')){const q=pre[+act.slice(4)];$('[data-id=sMin]').value=q[1];$('[data-id=sMax]').value=q[2];act='ok';}
      if(act==='clr')delete p.sf[f];
      if(act==='ok'){const a=$('[data-id=sMin]').value.trim(),b=$('[data-id=sMax]').value.trim();if(a||b)p.sf[f]={mode:'cond',op:'between',v:a,v2:b};else delete p.sf[f];}
      if(act==='clr'||act==='ok'){closePop();DB.cross=null;savePanos();renderMain();}});
    return;}
  const counts=new Map();for(const r of S.data){const k=rawKey(r[fd.i]);counts.set(k,(counts.get(k)||0)+1);}
  const keys=[...counts.keys()].sort(cmpKey);const lab=k=>k===BLANK?'(Boş)':fd.type==='number'?nf(0,4).format(+k):k;
  const sel=new Set(cur&&cur.in?[...listKeySet(fd,cur.in)]:[]);
  openPop(anchor,`<div class="slcpop"><div class="ph">${esc(f)}</div><input type="search" class="inp" data-id="sSrch" placeholder="Ara…">
    <div class="fvals" data-id="sVals"></div><div class="frow" style="justify-content:space-between"><button class="btn sm" data-act="clr">Tümü (temizle)</button><span class="small" data-id="sInfo"></span></div></div>`,act=>{
    if(act==='clr'){sel.clear();delete p.sf[f];DB.cross=null;savePanos();closePop();renderMain();}});
  const draw=()=>{const q=($('[data-id=sSrch]').value||'').toLocaleLowerCase('tr');const vis=keys.filter(k=>!q||lab(k).toLocaleLowerCase('tr').includes(q)).slice(0,600);
    $('[data-id=sVals]').innerHTML=vis.map(k=>`<label><input type="checkbox" data-k="${esc(k)}"${sel.has(k)?' checked':''}><span>${esc(lab(k))}</span><small>${fmtInt(counts.get(k))}</small></label>`).join('')||'<div class="small" style="padding:4px">Eşleşme yok</div>';
    $('[data-id=sInfo]').textContent=sel.size?`${sel.size} seçili`:'Tümü';};
  draw();$('[data-id=sSrch]').addEventListener('input',draw);
  $('[data-id=sVals]').addEventListener('change',e=>{const k=e.target.dataset.k;if(k==null)return;e.target.checked?sel.add(k):sel.delete(k);
    if(sel.size&&sel.size<keys.length)p.sf[f]={mode:'list',in:[...sel]};else delete p.sf[f];DB.cross=null;savePanos();$('[data-id=sInfo]').textContent=sel.size?`${sel.size} seçili`:'Tümü';
    clearTimeout(slicerPop.t);slicerPop.t=setTimeout(()=>{renderMain();},120);});
  setTimeout(()=>$('[data-id=sSrch]')&&$('[data-id=sSrch]').focus(),20);
}
/* --- sürükle, sırala, boyutlandır --- */
function bindPanoDnD(out,p){
  if(!DB.edit)return;const grid=$('.pgrid',out);
  $$('.pwh[draggable]',grid).forEach(h=>{
    h.addEventListener('dragstart',e=>{DB.drag=h.closest('.pw').dataset.w;h.closest('.pw').classList.add('dragging');try{e.dataTransfer.setData('text/plain','pw');e.dataTransfer.effectAllowed='move';}catch(er){}e.stopPropagation();});
    h.addEventListener('dragend',()=>{DB.drag=null;$$('.pw',grid).forEach(x=>x.classList.remove('dragging','dragover'));});});
  $$('.pw',grid).forEach(el=>{
    el.addEventListener('dragover',e=>{if(!DB.drag||DB.drag===el.dataset.w)return;e.preventDefault();e.stopPropagation();$$('.pw.dragover',grid).forEach(x=>x!==el&&x.classList.remove('dragover'));el.classList.add('dragover');});
    el.addEventListener('dragleave',e=>{if(!el.contains(e.relatedTarget))el.classList.remove('dragover');});
    el.addEventListener('drop',e=>{if(!DB.drag)return;e.preventDefault();e.stopPropagation();const from=p.widgets.findIndex(x=>x.id===DB.drag),to=p.widgets.findIndex(x=>x.id===el.dataset.w);
      if(from<0||to<0)return;const[w]=p.widgets.splice(from,1);p.widgets.splice(to,0,w);DB.drag=null;savePanos();renderMain();});});
  $$('.prs',grid).forEach(hd=>hd.addEventListener('pointerdown',e=>{
    e.preventDefault();e.stopPropagation();const el=hd.closest('.pw');const w=p.widgets.find(x=>x.id===el.dataset.w);if(!w)return;
    const gw=grid.clientWidth,colW=(gw-11*12)/12+12,rowH=72+12;const sx=e.clientX,sy=e.clientY,sw=w.w||6,sh=w.h||4;el.classList.add('resizing');
    const mv=ev=>{const nw=Math.max(2,Math.min(12,Math.round(sw+(ev.clientX-sx)/colW))),nh=Math.max(2,Math.min(12,Math.round(sh+(ev.clientY-sy)/rowH)));
      el.style.gridColumn='span '+nw;el.style.gridRow='span '+nh;el.dataset.nw=nw;el.dataset.nh=nh;};
    const up=()=>{document.removeEventListener('pointermove',mv);document.removeEventListener('pointerup',up);el.classList.remove('resizing');
      if(el.dataset.nw){w.w=+el.dataset.nw;w.h=+el.dataset.nh;savePanos();}renderMain();};
    document.addEventListener('pointermove',mv);document.addEventListener('pointerup',up);}));
}
/* --- otomatik pano --- */
function autoWidgets(){
  const F=S.fields;const nums=F.filter(f=>f.type==='number'&&!/(^|\s)(no|id|kod|kodu|numara|numarası)$/i.test(f.name));
  const dat=F.find(f=>f.type==='date');
  const txt=F.filter(f=>f.type==='text').map(f=>({f,c:distinctCount(f,41)})).filter(x=>x.c>1&&x.c<=40).sort((a,b)=>a.c-b.c).map(x=>x.f);
  const m=nums.length?nums[nums.length>2?nums.length-2:0]:null;
  const big=nums.slice().sort((a,b)=>{let sa=0,sb=0;for(const r of S.data.slice(0,500)){sa+=Math.abs(r[a.i]||0);sb+=Math.abs(r[b.i]||0);}return sb-sa;});
  const main=big[0]||m;const v=main?{f:main.name,agg:'sum'}:{f:COUNT_F,agg:'count'};
  const W=[];const add=w=>W.push({id:uid(),D:{},...w});
  add({type:'kpi',w:3,h:2,K:{f:v.f===COUNT_F?'':v.f,agg:v.agg,dateF:dat?dat.name:'',grain:'ym',cmp:dat?'prev':'none',show:'total'}});
  add({type:'kpi',w:3,h:2,K:{f:'',agg:'count',dateF:dat?dat.name:'',grain:'ym',cmp:dat?'prev':'none'}});
  if(big[1])add({type:'kpi',w:3,h:2,K:{f:big[1].name,agg:'sum',dateF:dat?dat.name:'',grain:'ym',cmp:dat?'prev':'none'}});
  if(txt[0])add({type:'kpi',w:3,h:2,title:'Farklı '+txt[txt.length-1].name,K:{f:txt[txt.length-1].name,agg:'distinct'}});
  if(dat)add({type:'chart',w:8,h:4,L:{rows:[{f:dat.name,grp:'ym',sort:'asc'}],cols:txt[0]&&distinctCount(txt[0],9)<=6?[{f:txt[0].name}]:[],vals:[v],chart:'area',max:60},D:{smooth:true,markers:false}});
  if(txt[0])add({type:'chart',w:dat?4:6,h:4,L:{rows:[{f:txt[0].name,sort:'vdesc'}],cols:[],vals:[v],chart:'donut',max:12},D:{legend:'bottom'}});
  if(txt[1])add({type:'chart',w:6,h:4,L:{rows:[{f:txt[1].name,sort:'vdesc'}],cols:[],vals:[v],chart:'hbar',max:10},D:{labels:true}});
  if(txt[2]||txt[0])add({type:'chart',w:6,h:4,L:{rows:[{f:(txt[2]||txt[0]).name,sort:'vdesc'}],cols:[],vals:[v],chart:'treemap',max:20},D:{}});
  if(txt[0]&&dat)add({type:'table',w:12,h:4,L:{rows:[{f:txt[0].name,sort:'vdesc'}].concat(txt[1]?[{f:txt[1].name,sort:'vdesc'}]:[]),cols:[{f:dat.name,grp:'y'}],vals:[v]},T:{heat:true,tot:true}});
  else if(txt[0])add({type:'table',w:12,h:4,L:{rows:[{f:txt[0].name,sort:'vdesc'}],cols:[],vals:[v]},T:{tot:true}});
  return W;
}
/* --- pivottan panoya ekle --- */
async function pinToPano(anchor){
  await loadPanos();
  const make=()=>({id:uid(),type:S.view==='table'?'table':'chart',w:6,h:4,title:'',
    L:{rows:clone(S.rows),cols:clone(S.cols),vals:S.vals.length?clone(S.vals):[{f:COUNT_F,agg:'count',show:'v'}],filters:clone(S.filters),chart:S.chart,max:S.opts.max},
    D:clone(S.design||{}),hidden:[...S.hidden],T:{heat:S.opts.heat,tot:S.opts.tot,cf:clone(S.cf||[])}});
  if(!S.rows.length&&!S.cols.length&&!S.vals.length){toast('Önce bir tablo veya grafik oluşturun.');return;}
  const put=p=>{p.widgets.push(make());DB.cur=p.id;savePanos();toast(`"${p.name}" panosuna eklendi. Görmek için Pano sekmesine geçin.`,3500);};
  if(!DB.list.length){put(newPano('Pano 1'));return;}
  if(DB.list.length===1){put(DB.list[0]);return;}
  openPop(anchor,'<div class="pl">Hangi panoya?</div>'+DB.list.map(p=>pi('p:'+p.id,esc(p.name),p.id===DB.cur)).join('')+'<hr>'+pi('new','＋ Yeni pano'),k=>{closePop();
    if(k==='new')askName('Yeni pano','Pano '+(DB.list.length+1),n=>put(newPano(n)));else put(DB.list.find(p=>p.id===k.slice(2)));});
}
/* --- PNG dışa aktarma --- */
async function exportPanoPNG(){
  const grid=$('.pgrid');if(!grid){toast('Önce bir pano açın.');return;}
  const cs=getComputedStyle(ROOT);const V=n=>cs.getPropertyValue('--'+n).trim()||'#fff';
  const gr=grid.getBoundingClientRect();const pad=24,head=44,sc=2;const W=Math.ceil(gr.width+pad*2),H=Math.ceil(gr.height+pad*2+head);
  const cv=document.createElement('canvas');cv.width=W*sc;cv.height=H*sc;const g=cv.getContext('2d');g.scale(sc,sc);
  g.fillStyle=V('bg');g.fillRect(0,0,W,H);const p=curPano();
  g.fillStyle=V('text');g.font='700 18px Segoe UI, Roboto, Arial, sans-serif';g.fillText(p.name,pad,pad+18);
  g.fillStyle=V('muted');g.font='12px Segoe UI, Roboto, Arial, sans-serif';const slc=$$('.pslc .slc').map(b=>{const k=b.querySelector('b'),v=b.querySelector('span');return (k?k.textContent:'')+': '+(v?v.textContent.replace(/[()]/g,''):'');}).join('  ·  ');
  g.fillText((S.name||'')+(slc?'  ·  '+slc:''),pad,pad+36);
  const rr=(x,y,w,h,r)=>{g.beginPath();g.moveTo(x+r,y);g.arcTo(x+w,y,x+w,y+h,r);g.arcTo(x+w,y+h,x,y+h,r);g.arcTo(x,y+h,x,y,r);g.arcTo(x,y,x+w,y,r);g.closePath();};
  const loadImg=src=>new Promise(res=>{const im=new Image();im.onload=()=>res(im);im.onerror=()=>res(null);im.src=src;});
  for(const el of $$('.pw',grid)){
    const b=el.getBoundingClientRect();const x=b.left-gr.left+pad,y=b.top-gr.top+pad+head;
    g.fillStyle=V('surface');rr(x,y,b.width,b.height,12);g.fill();g.strokeStyle=V('line');g.lineWidth=1;g.stroke();
    const t=$('.pwt',el);g.fillStyle=V('text');g.font='700 13.5px Segoe UI, Roboto, Arial, sans-serif';g.fillText(t?t.textContent:'',x+14,y+24,b.width-28);
    const st=$('.pws',el);if(st){g.fillStyle=V('muted');g.font='11.5px Segoe UI, Roboto, Arial, sans-serif';g.fillText(st.textContent,x+14,y+40,b.width-28);}
    const body=$('.pwb',el);const bb=body.getBoundingClientRect();const bx=bb.left-gr.left+pad,by=bb.top-gr.top+pad+head;
    const svg=$('svg',body);
    if(svg){const im=await loadImg(URL.createObjectURL(new Blob([new XMLSerializer().serializeToString(svg)],{type:'image/svg+xml'})));if(im)g.drawImage(im,bx+10,by+4);}
    else if($('table',body)){const M=tableMatrix($('table',body));g.font='11.5px Segoe UI, Roboto, Arial, sans-serif';const rows=Math.min(M.length,Math.floor((bb.height-10)/18));
      const cols=M[0]?M[0].length:0;const cw=(bb.width-20)/Math.max(1,cols);
      for(let i=0;i<rows;i++){g.fillStyle=i<1?V('muted'):V('text');for(let j=0;j<cols;j++){let v=M[i][j];if(typeof v==='number')v=nf(0,S.opts.dec).format(v);g.textAlign=typeof M[i][j]==='number'?'right':'left';
        g.fillText(String(v??''),typeof M[i][j]==='number'?bx+10+cw*(j+1)-6:bx+10+cw*j,by+16+i*18,cw-8);}g.textAlign='left';}}
    else{const txt=body.textContent.trim();g.fillStyle=V('text2');g.font='13px Segoe UI, Roboto, Arial, sans-serif';let line='',yy=by+18;
      for(const w of txt.split(/\s+/)){const t2=line?line+' '+w:w;if(g.measureText(t2).width>bb.width-24&&line){g.fillText(line,bx+12,yy);yy+=18;line=w;if(yy>by+bb.height-6)break;}else line=t2;}if(yy<=by+bb.height-6)g.fillText(line,bx+12,yy);}
  }
  cv.toBlob(b=>dl(b,safeName(p.name)+'.png'),'image/png');
}
/* --- bileşen düzenleyici --- */
const fieldOptions=(sel,o)=>{o=o||{};const list=[...(o.vals?[{name:'Kayıt Sayısı',key:COUNT_F,type:'count'}]:[]),...S.fields.filter(f=>!o.types||o.types.includes(f.type)).map(f=>({name:f.name,key:f.name,type:f.type})),
  ...(o.vals?S.calc.filter(c=>c.level==='agg'&&c.fn).map(c=>({name:c.name,key:c.name,type:'calc'})):[])];
  return (o.none!=null?`<option value="">${esc(o.none)}</option>`:'')+list.map(f=>`<option value="${esc(f.key)}"${f.key===sel?' selected':''}>${esc(f.name)}${f.type==='calc'?' (ƒx)':''}</option>`).join('');};
const aggOptions=(f,sel)=>{const fd=fieldOf(f);return (fd?AGG_BY_TYPE[fd.type]:['count']).map(a=>`<option value="${a}"${a===sel?' selected':''}>${AGG[a]}</option>`).join('');};
const grpOptions=sel=>Object.keys(GRP).map(g=>`<option value="${g}"${g===(sel||'ym')?' selected':''}>${GRP[g]}</option>`).join('');
const optList=(pairs,sel)=>pairs.map(([v,l])=>`<option value="${v}"${String(v)===String(sel??'')?' selected':''}>${l}</option>`).join('');
function designSection(D,kind){
  const pals=Object.keys(PAL_NAMES).map(k=>{const cols=k==='tek'?palette({palette:'tek',color:D.color}):(PALS[k]||CH().pal);
    return `<button type="button" data-pal="${k}" class="${(D.palette||'tema')===k?'on':''}" title="${esc(PAL_NAMES[k])}">${cols.slice(0,5).map(c=>`<i style="background:${c}"></i>`).join('')}</button>`;}).join('');
  const chartOnly=kind==='chart';
  return `<div class="wsec"><h4>Görünüm ${hq('tasarim','Grafik tasarımı')}</h4>
    ${chartOnly?`<div class="wrow"><span>Renk paleti</span><div class="pals">${pals}</div></div>`:''}
    <div class="wrow"><span>${chartOnly?'Ana renk':'Vurgu rengi'}</span><div class="wrow2"><input type="color" data-k="D.color" value="${esc(/^#[0-9a-f]{6}$/i.test(D.color||'')?D.color:CH().pal[0])}" style="width:44px;height:28px;border:1px solid var(--line);border-radius:6px;padding:1px"><span class="small">${chartOnly?'"Tek renk tonları" paletinde kullanılır':'KPI çizgisi ve hedef çubuğu'}</span></div></div>
    ${chartOnly?`<div class="wrow"><span>Açıklama</span><select class="inp" data-k="D.legend">${optList([['top','Üstte'],['bottom','Altta'],['none','Gizli']],D.legend||'top')}</select></div>
    <div class="wrow"><span>Gösterim</span><div class="cbs"><label><input type="checkbox" data-k="D.labels"${D.labels?' checked':''}> Değer etiketleri</label><label><input type="checkbox" data-k="D.grid"${D.grid!==false?' checked':''}> Izgara</label><label><input type="checkbox" data-k="D.smooth"${D.smooth?' checked':''}> Yumuşak çizgi</label><label><input type="checkbox" data-k="D.markers"${D.markers!==false?' checked':''}> Noktalar</label></div></div>`:''}
    <div class="wrow"><span>Alt başlık</span><input class="inp" data-k="D.subtitle" value="${esc(D.subtitle||'')}" placeholder="isteğe bağlı açıklama"></div></div>
  <div class="wsec"><h4>Sayı biçimi</h4>
    <div class="wrow"><span>Ondalık</span><select class="inp" data-k="D.dec">${optList([['','Otomatik'],['0','0'],['1','1'],['2','2'],['3','3']],D.dec??'')}</select></div>
    <div class="wrow"><span>Önek / sonek</span><div class="wrow2"><input class="inp" data-k="D.prefix" value="${esc(D.prefix||'')}" placeholder="ör. ₺"><input class="inp" data-k="D.suffix" value="${esc(D.suffix||'')}" placeholder="ör.  adet"></div></div>
    <div class="wrow"><span>Kısa sayılar</span><label class="small"><input type="checkbox" data-k="D.compact"${D.compact!==false?' checked':''}> 1,2 Mn / 350 B biçimi (eksen, etiket)</label></div></div>
  ${chartOnly?`<div class="wsec"><h4>Eksenler ve hedef</h4>
    <div class="wrow"><span>Eksen başlıkları</span><div class="wrow2"><input class="inp" data-k="D.xTitle" value="${esc(D.xTitle||'')}" placeholder="Yatay"><input class="inp" data-k="D.yTitle" value="${esc(D.yTitle||'')}" placeholder="Dikey"></div></div>
    <div class="wrow"><span>Değer ekseni</span><div class="wrow2"><input class="inp" data-k="D.yMin" value="${esc(D.yMin??'')}" placeholder="En az (otomatik)"><input class="inp" data-k="D.yMax" value="${esc(D.yMax??'')}" placeholder="En çok (otomatik)"></div></div>
    <div class="wrow"><span>Hedef çizgisi</span><div class="wrow2"><input class="inp" data-k="D.target" value="${esc(D.target??'')}" placeholder="Değer"><input class="inp" data-k="D.targetLabel" value="${esc(D.targetLabel||'')}" placeholder="Etiket (Hedef)"></div></div></div>`:''}`;
}
function filterRowsHTML(L){
  const fl=L.filters||{};
  return Object.keys(fl).map(f=>{const fd=fieldOf(f);if(!fd||fd.i<0)return '';const cur=fl[f]||{};const inS=cur.mode==='list'&&Array.isArray(cur.in)?listKeySet(fd,cur.in):new Set();
    const counts=new Map();for(const r of S.data){const k=rawKey(r[fd.i]);counts.set(k,(counts.get(k)||0)+1);}
    const keys=[...counts.keys()].sort(cmpKey).slice(0,400);const lab=k=>k===BLANK?'(Boş)':fd.type==='date'?fmtDate(+k,false):fd.type==='number'?nf(0,4).format(+k):k;
    return `<div class="wflt"><div class="wrow2"><b style="flex:1;font-size:12.5px">${esc(f)}</b><span class="small">Ctrl/⌘ ile çoklu seçim</span><button class="xbtn" data-fx="${esc(f)}" title="Filtreyi kaldır">×</button></div>
      <select multiple data-fsel="${esc(f)}">${keys.map(k=>`<option value="${esc(k)}"${inS.has(k)?' selected':''}>${esc(lab(k))}</option>`).join('')}</select></div>`;}).join('');
}
function editorForm(d){
  const L=d.L=d.L||{rows:[],cols:[],vals:[],filters:{}};d.D=d.D||{};
  const r0=(L.rows||[])[0]||{},r1=(L.rows||[])[1]||{},c0=(L.cols||[])[0]||{};
  const isDate=f=>{const fd=fieldOf(f);return fd&&fd.type==='date';};
  const size=`<div class="wsec"><h4>Boyut</h4><div class="wrow"><span>Genişlik / yükseklik</span><div class="wrow2"><select class="inp" data-k="w">${optList([[3,'Dar (3/12)'],[4,'4/12'],[6,'Yarım (6/12)'],[8,'8/12'],[12,'Tam genişlik']],d.w)}</select><select class="inp" data-k="h">${optList([[2,'Kısa'],[3,'Orta-kısa'],[4,'Orta'],[5,'Orta-uzun'],[6,'Uzun'],[8,'Çok uzun']],d.h)}</select></div></div></div>`;
  const flt=`<div class="wsec"><h4>Bileşen filtresi</h4><div data-id="wFlts">${filterRowsHTML(L)}</div>
    <div class="wrow"><span>Filtre ekle</span><select class="inp" data-act2="addflt">${fieldOptions('',{none:'— alan seçin —',types:['text','number','date']})}</select></div>
    <div class="small">Bu filtre yalnızca bu bileşene uygulanır; panodaki dilimleyiciler ayrıca tüm bileşenlere uygulanır.</div></div>`;
  const vals=()=>`<div class="wvals">${(L.vals||[]).map((v,i)=>`<div class="wrow2"><select class="inp" data-vf="${i}">${fieldOptions(v.f,{vals:true})}</select><select class="inp" data-va="${i}" style="flex:0 0 128px">${aggOptions(v.f,v.agg)}</select>${(L.vals||[]).length>1?`<button class="xbtn" data-vx="${i}" title="Kaldır">×</button>`:''}</div>`).join('')}
    <button class="btn sm" data-act2="addval" style="margin-top:4px">＋ Değer ekle</button></div>`;
  let h=`<div class="wtypes">${[['chart','Grafik'],['kpi','KPI kartı'],['table','Tablo'],['text','Metin']].map(([t,l])=>`<button data-wt="${t}" class="${d.type===t?'on':''}">${l}</button>`).join('')}</div>
    <div class="wrow"><span>Başlık</span><input class="inp" data-k="title" value="${esc(d.title||'')}" placeholder="${esc(autoTitle(d)||'Başlık')}"></div>`;
  if(d.type==='chart'){
    h+=`<div class="wsec"><h4>Grafik türü</h4><div class="ctypes">${Object.keys(CT_NAME).map(t=>`<button data-ct="${t}" class="${(L.chart||'bar')===t?'on':''}">${ctIcon(t)}${CT_NAME[t]}</button>`).join('')}</div></div>
      <div class="wsec"><h4>Veri</h4>
      <div class="wrow"><span>Kategori (eksen)</span><div class="wrow2"><select class="inp" data-k="cat">${fieldOptions(r0.f||'',{none:'— yok (toplam) —',types:['text','number','date']})}</select>${isDate(r0.f)?`<select class="inp" data-k="catgrp" style="flex:0 0 112px">${grpOptions(r0.grp)}</select>`:''}</div></div>
      <div class="wrow"><span>Alt kategori</span><div class="wrow2"><select class="inp" data-k="cat2">${fieldOptions(r1.f||'',{none:'— yok —',types:['text','number','date']})}</select>${isDate(r1.f)?`<select class="inp" data-k="cat2grp" style="flex:0 0 112px">${grpOptions(r1.grp)}</select>`:''}</div></div>
      <div class="wrow"><span>Seri (renk)</span><div class="wrow2"><select class="inp" data-k="ser">${fieldOptions(c0.f||'',{none:'— yok —',types:['text','number','date']})}</select>${isDate(c0.f)?`<select class="inp" data-k="sergrp" style="flex:0 0 112px">${grpOptions(c0.grp)}</select>`:''}</div></div>
      <div class="wrow" style="align-items:start"><span style="padding-top:6px">Değerler</span>${vals()}</div>
      <div class="wrow"><span>Sıralama</span><select class="inp" data-k="sort">${optList([['asc','Kategori A → Z'],['desc','Kategori Z → A'],['vdesc','Değere göre (büyükten küçüğe)'],['vasc','Değere göre (küçükten büyüğe)']],r0.sort||'asc')}</select></div>
      <div class="wrow"><span>En fazla kategori</span><input class="inp" type="number" min="1" max="500" data-k="max" value="${esc(L.max||12)}"></div>
      ${(L.rows||[]).length>2||(L.cols||[]).length>1?'<div class="small">Bu bileşen pivottan eklendi; burada görünmeyen ek satır/sütun alanları korunur.</div>':''}</div>`
      +designSection(d.D,'chart')+flt+size;
  }else if(d.type==='kpi'){const K=d.K=d.K||{};
    h+=`<div class="wsec"><h4>Değer</h4>
      <div class="wrow"><span>Alan / özet</span><div class="wrow2"><select class="inp" data-k="K.f">${fieldOptions(K.f||COUNT_F,{vals:true})}</select><select class="inp" data-k="K.agg" style="flex:0 0 128px">${aggOptions(K.f||COUNT_F,K.agg||(K.f?'sum':'count'))}</select></div></div>
      <div class="wrow"><span>Tarih alanı</span><div class="wrow2"><select class="inp" data-k="K.dateF">${fieldOptions(K.dateF||'',{none:'— yok —',types:['date']})}</select><select class="inp" data-k="K.grain" style="flex:0 0 112px">${optList([['y','Yıl'],['q','Çeyrek'],['ym','Ay'],['d','Gün']],K.grain||'ym')}</select></div></div>
      <div class="wrow"><span>Gösterilecek</span><select class="inp" data-k="K.show">${optList([['total','Toplam (seçili dönemin tamamı)'],['last','Son dönem']],K.show||'total')}</select></div>
      <div class="wrow"><span>Karşılaştırma</span><select class="inp" data-k="K.cmp">${optList([['none','Yok'],['prev','Son dönem / önceki dönem'],['target','Hedefe göre']],K.cmp||'none')}</select></div>
      <div class="wrow"><span>Hedef değeri</span><input class="inp" data-k="K.target" value="${esc(K.target??'')}" placeholder="ör. 5000000"></div>
      <div class="wrow"><span>Yön</span><select class="inp" data-k="K.good">${optList([['up','Artış iyidir'],['down','Azalış iyidir (ör. maliyet, iade)']],K.good||'up')}</select></div>
      <div class="wrow"><span>Eğilim çizgisi</span><label class="small"><input type="checkbox" data-k="K.spark"${K.spark!==false?' checked':''}> Tarih alanı seçiliyse küçük eğilim grafiği</label></div></div>`
      +designSection(d.D,'kpi')+flt+size;
  }else if(d.type==='table'){const T=d.T=d.T||{};
    h+=`<div class="wsec"><h4>Veri</h4>
      <div class="wrow"><span>Satırlar</span><div class="wrow2"><select class="inp" data-k="cat">${fieldOptions(r0.f||'',{none:'— yok (toplam) —',types:['text','number','date']})}</select>${isDate(r0.f)?`<select class="inp" data-k="catgrp" style="flex:0 0 112px">${grpOptions(r0.grp)}</select>`:''}</div></div>
      <div class="wrow"><span>Alt satırlar</span><div class="wrow2"><select class="inp" data-k="cat2">${fieldOptions(r1.f||'',{none:'— yok —',types:['text','number','date']})}</select>${isDate(r1.f)?`<select class="inp" data-k="cat2grp" style="flex:0 0 112px">${grpOptions(r1.grp)}</select>`:''}</div></div>
      <div class="wrow"><span>Sütunlar</span><div class="wrow2"><select class="inp" data-k="ser">${fieldOptions(c0.f||'',{none:'— yok —',types:['text','number','date']})}</select>${isDate(c0.f)?`<select class="inp" data-k="sergrp" style="flex:0 0 112px">${grpOptions(c0.grp)}</select>`:''}</div></div>
      <div class="wrow" style="align-items:start"><span style="padding-top:6px">Değerler</span>${vals()}</div>
      <div class="wrow"><span>Sıralama</span><select class="inp" data-k="sort">${optList([['asc','A → Z'],['desc','Z → A'],['vdesc','Değere göre (büyükten küçüğe)'],['vasc','Değere göre (küçükten büyüğe)']],r0.sort||'asc')}</select></div>
      <div class="wrow"><span>Seçenekler</span><div class="cbs"><label><input type="checkbox" data-k="T.heat"${T.heat?' checked':''}> Isı haritası</label><label><input type="checkbox" data-k="T.tot"${T.tot!==false?' checked':''}> Toplamlar</label></div></div>
      <div class="wrow"><span>En fazla satır</span><input class="inp" type="number" min="1" data-k="T.limit" value="${esc(T.limit||300)}"></div></div>`
      +`<div class="wsec"><h4>Sayı biçimi</h4><div class="wrow"><span>Ondalık</span><select class="inp" data-k="D.dec">${optList([['','Otomatik'],['0','0'],['1','1'],['2','2'],['3','3']],d.D.dec??'')}</select></div></div>`+flt+size;
  }else{const X=d.X=d.X||{};
    h+=`<div class="wsec"><h4>Metin</h4><textarea class="inp" data-k="X.body" style="min-height:140px;font-family:inherit" placeholder="Not, açıklama veya bölüm başlığı yazın. **kalın** yazmak için iki yıldız kullanın.">${esc(X.body||'')}</textarea>
      <div class="wrow"><span>Yazı boyutu</span><select class="inp" data-k="X.size">${optList([['sm','Küçük'],['md','Normal'],['lg','Büyük'],['xl','Çok büyük']],X.size||'md')}</select></div>
      <div class="wrow"><span>Hizalama</span><select class="inp" data-k="X.align">${optList([['left','Sola'],['center','Ortaya']],X.align||'left')}</select></div></div>`+size;
  }
  return h;
}
function setPath(o,path,v){const ks=path.split('.');let t=o;for(let i=0;i<ks.length-1;i++){t[ks[i]]=t[ks[i]]||{};t=t[ks[i]];}t[ks[ks.length-1]]=v;}
function openWidgetEditor(w,type){
  const p=curPano();if(!p)return;
  const isNew=!w;const firstNum=S.fields.find(f=>f.type==='number');const firstTxt=S.fields.find(f=>f.type==='text');
  const d=w?clone(w):{id:uid(),type:type||'chart',w:type==='kpi'?3:type==='text'?4:6,h:type==='kpi'||type==='text'?2:4,title:'',D:{},
    L:{rows:firstTxt?[{f:firstTxt.name,sort:'vdesc'}]:[],cols:[],vals:[firstNum?{f:firstNum.name,agg:'sum'}:{f:COUNT_F,agg:'count'}],filters:{},chart:'bar',max:12},
    K:{f:firstNum?firstNum.name:'',agg:firstNum?'sum':'count'},T:{tot:true},X:{}};
  openModal(isNew?'Yeni bileşen':'Bileşeni düzenle',`<div class="wed"><div class="wform" data-id="wForm"></div><div><div class="wprev" data-id="wPrev"></div><div class="small" style="margin-top:8px">Önizleme panodaki dilimleyicilerle süzülmüş veriyi kullanır.</div></div></div>
    <div class="frow" style="justify-content:flex-end;margin-top:14px"><button class="btn" data-close>İptal</button><button class="btn pri" data-id="wSave">${isNew?'Panoya ekle':'Kaydet'}</button></div>`,'wide');
  const form=$('[data-id=wForm]'),prev=$('[data-id=wPrev]');
  const rowsOf=()=>panoData(p).base;
  const preview=()=>{const pw=Math.min(prev.clientWidth-28,Math.max(260,(d.w||6)*84));const ph=Math.max(2,d.h||4)*84-12;
    prev.innerHTML=`<div class="pw" style="width:${pw}px;height:${ph}px"><div class="pwh"><span class="pwt">${esc(d.title||autoTitle(d))}</span></div>${d.D&&d.D.subtitle?`<div class="pws">${esc(d.D.subtitle)}</div>`:''}<div class="pwb"></div></div>`;
    try{drawWidgetBody(d,$('.pwb',prev),rowsOf(),false);}catch(e){$('.pwb',prev).innerHTML=`<div class="pw-msg">${esc(e.message)}</div>`;}};
  const draw=()=>{form.innerHTML=editorForm(d);preview();};
  const sync=()=>{
    $$('[data-k]',form).forEach(el=>{const k=el.dataset.k;let v=el.type==='checkbox'?el.checked:el.value;
      if(['cat','cat2','ser','catgrp','cat2grp','sergrp','sort','max'].includes(k))return;
      if(k==='w'||k==='h')v=+v;setPath(d,k,v);});
    if(d.type==='chart'||d.type==='table'){const L=d.L;const g=k=>{const el=$(`[data-k=${k}]`,form);return el?el.value:'';};
      const old=L.rows||[];const rest=old.slice(2);const rows=[];
      if(g('cat'))rows.push({f:g('cat'),grp:fieldOf(g('cat'))&&fieldOf(g('cat')).type==='date'?(g('catgrp')||'ym'):undefined,sort:g('sort')||'asc'});
      if(g('cat2'))rows.push({f:g('cat2'),grp:fieldOf(g('cat2'))&&fieldOf(g('cat2')).type==='date'?(g('cat2grp')||'ym'):undefined,sort:'asc'});
      L.rows=rows.concat(rows.length===2?rest:[]);
      const c=g('ser');L.cols=c?[{f:c,grp:fieldOf(c)&&fieldOf(c).type==='date'?(g('sergrp')||'y'):undefined,sort:'asc'}].concat((L.cols||[]).slice(1)):[];
      if(d.type==='chart')L.max=Math.max(1,+g('max')||12);
      $$('[data-fsel]',form).forEach(sel=>{const f=sel.dataset.fsel;const vs=[...sel.selectedOptions].map(o=>o.value);if(vs.length)L.filters[f]={mode:'list',in:vs};else L.filters[f]={mode:'list',in:[]};});}
    if(d.type==='kpi'&&d.K){if(d.K.f===COUNT_F)d.K.f='';const fd=fieldOf(d.K.f||COUNT_F);if(fd&&!AGG_BY_TYPE[fd.type].includes(d.K.agg))d.K.agg=defAgg(fd);}
  };
  let t;const later=(full)=>{clearTimeout(t);t=setTimeout(()=>{sync();if(full)draw();else preview();},120);};
  form.addEventListener('input',e=>{if(e.target.matches('textarea,input[type=text],input:not([type]),input[type=number]'))later(false);});
  form.addEventListener('change',e=>{const el=e.target;
    if(el.dataset.vf!=null){const i=+el.dataset.vf;d.L.vals[i].f=el.value;const fd=fieldOf(el.value);if(fd&&!AGG_BY_TYPE[fd.type].includes(d.L.vals[i].agg))d.L.vals[i].agg=defAgg(fd);sync();draw();return;}
    if(el.dataset.va!=null){d.L.vals[+el.dataset.va].agg=el.value;sync();preview();return;}
    if(el.dataset.act2==='addflt'){if(el.value){sync();d.L.filters=d.L.filters||{};d.L.filters[el.value]={mode:'list',in:[]};draw();}return;}
    const full=['cat','cat2','ser','K.f','K.dateF','K.cmp'].includes(el.dataset.k);sync();if(full)draw();else preview();});
  form.addEventListener('click',e=>{const b=e.target.closest('button');if(!b||b.classList.contains('hq'))return;
    if(b.dataset.wt){sync();d.type=b.dataset.wt;if(d.type==='kpi'){d.w=Math.min(d.w,4);d.h=Math.min(d.h,3);}draw();return;}
    if(b.dataset.ct){sync();d.L.chart=b.dataset.ct;draw();return;}
    if(b.dataset.pal){sync();d.D.palette=b.dataset.pal;draw();return;}
    if(b.dataset.act2==='addval'){sync();d.L.vals.push(firstNum?{f:firstNum.name,agg:'sum'}:{f:COUNT_F,agg:'count'});draw();return;}
    if(b.dataset.vx!=null){sync();d.L.vals.splice(+b.dataset.vx,1);draw();return;}
    if(b.dataset.fx){sync();delete d.L.filters[b.dataset.fx];draw();return;}});
  $('[data-id=wSave]').onclick=()=>{sync();
    if(d.L&&d.L.filters)for(const f of Object.keys(d.L.filters))if(!d.L.filters[f].in||!d.L.filters[f].in.length)delete d.L.filters[f];
    if(isNew)p.widgets.push(d);else{const i=p.widgets.findIndex(x=>x.id===d.id);if(i>-1)p.widgets[i]=d;}
    savePanos();closeModal();renderMain();toast(isNew?'Bileşen panoya eklendi.':'Bileşen güncellendi.');};
  draw();
}
/* --- pivot grafik tasarımı --- */
function openDesign(){
  const d={type:'chart',D:clone(S.design||{})};
  openModal('Grafik tasarımı',`<div class="wform" data-id="dForm" style="max-height:none">
    <div class="wrow"><span>Başlık</span><input class="inp" data-k="D.title" value="${esc(d.D.title||'')}" placeholder="Otomatik başlık"></div>
    <div class="wrow"><span>Başlığı göster</span><label class="small"><input type="checkbox" data-k="D.showTitle"${d.D.showTitle!==false?' checked':''}> Grafiğin üstünde başlık</label></div>
    ${designSection(d.D,'chart')}</div>
    <div class="frow" style="justify-content:flex-end;margin-top:14px"><button class="btn" data-id="dReset" style="margin-right:auto">Varsayılana dön</button><button class="btn pri" data-close>Tamam</button></div>`,'sm');
  const form=$('[data-id=dForm]');
  const sync=()=>{$$('[data-k]',form).forEach(el=>setPath(d,el.dataset.k,el.type==='checkbox'?el.checked:el.value));S.design=d.D;renderMain();};
  let t;form.addEventListener('input',()=>{clearTimeout(t);t=setTimeout(sync,150);});form.addEventListener('change',sync);
  form.addEventListener('click',e=>{const b=e.target.closest('[data-pal]');if(!b)return;d.D.palette=b.dataset.pal;$$('[data-pal]',form).forEach(x=>x.classList.toggle('on',x===b));sync();});
  $('[data-id=dReset]').onclick=()=>{S.design={};closeModal();renderMain();};
}
$('[data-id=bDesign]').onclick=openDesign;
$('[data-id=bPin]').onclick=e=>pinToPano(e.currentTarget);


/* ============================== Koşullu biçimlendirme ============================== */
const ICONSETS={arrows:{ad:'Oklar',ch:['▲','▶','▼'],col:['#1e9e4a','#d99a00','#d9363e']},lights:{ad:'Trafik ışıkları',ch:['●','●','●'],col:['#1e9e4a','#f0b400','#d9363e']},
  signs:{ad:'İşaretler',ch:['✔','!','✖'],col:['#1e9e4a','#d99a00','#d9363e']},flags:{ad:'Bayraklar',ch:['⚑','⚑','⚑'],col:['#1e9e4a','#d99a00','#d9363e']},
  stars:{ad:'Yıldızlar',ch:['★','★','☆'],col:['#d99a00','#f2c94c','#9aa3af']}};
const CF_SCALES=[['Yüksek yeşil, düşük kırmızı',['#f8696b','#ffeb84','#63be7b']],['Yüksek kırmızı, düşük yeşil',['#63be7b','#ffeb84','#f8696b']],['Beyaz → yeşil',['#fcfcff','','#63be7b']],
  ['Beyaz → kırmızı',['#fcfcff','','#f8696b']],['Mavi – beyaz – kırmızı',['#5a8ac6','#fcfcff','#f8696b']],['Beyaz → mavi',['#fcfcff','','#5a8ac6']]];
const CF_FMTS={red:{ad:'Açık kırmızı dolgu, koyu kırmızı metin',bg:'#ffc7ce',fg:'#9c0006'},yellow:{ad:'Sarı dolgu, koyu sarı metin',bg:'#ffeb9c',fg:'#9c5700'},
  green:{ad:'Yeşil dolgu, koyu yeşil metin',bg:'#c6efce',fg:'#006100'},redfill:{ad:'Kırmızı dolgu, beyaz metin',bg:'#e0464e',fg:'#ffffff'},
  redtext:{ad:'Kırmızı metin',fg:'#c00000'},greentext:{ad:'Yeşil metin',fg:'#0a7a32'},bold:{ad:'Yalnızca kalın',bold:true},custom:{ad:'Özel biçim…'}};
const CF_OPS={gt:'Büyüktür',gte:'Büyük veya eşittir',lt:'Küçüktür',lte:'Küçük veya eşittir',between:'Arasında',notbetween:'Arasında değil',eq:'Eşittir',ne:'Eşit değildir',
  top:'İlk N (en büyük)',bottom:'Son N (en küçük)',toppct:'İlk %N',bottompct:'Son %N',aboveavg:'Ortalamanın üstünde',belowavg:'Ortalamanın altında'};
const CF_TYPES={scale:'Renk ölçeği',bar:'Veri çubuğu',icon:'Simge kümesi',rule:'Hücre kuralı'};
const idOf=el=>el.id||(el.dataset&&el.dataset.id)||'';
const vkey=v=>v.f+'|'+v.agg+'|'+(v.show||'v');
const cfNum=x=>{if(x==null||x==='')return null;if(typeof x==='number')return x;const t=String(x).trim();
  if(/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(t))return parseFloat(t.replace(/\./g,'').replace(',','.'));return parseNum(t);};
function hexA(hex,a){if(!/^#[0-9a-f]{6}$/i.test(hex||''))return hex;const p=[1,3,5].map(i=>parseInt(hex.slice(i,i+2),16));return `rgba(${p.join(',')},${a})`;}
function autoText(hex){if(!/^#[0-9a-f]{6}$/i.test(hex||''))return null;const p=[1,3,5].map(i=>parseInt(hex.slice(i,i+2),16)/255).map(c=>c<=0.03928?c/12.92:((c+0.055)/1.055)**2.4);
  const L=0.2126*p[0]+0.7152*p[1]+0.0722*p[2];return L<0.32?'#ffffff':'#1d2430';}
function cfStats(a){const s=a.slice().sort((p,q)=>p-q),n=s.length;if(!n)return null;
  return{min:s[0],max:s[n-1],avg:s.reduce((p,q)=>p+q,0)/n,med:n%2?s[(n-1)/2]:(s[n/2-1]+s[n/2])/2,sorted:s,n,maxAbs:Math.max(Math.abs(s[0]),Math.abs(s[n-1]))||1};}
function cfMatch(rule,x,st,k){const a=cfNum(rule.v),b=cfNum(rule.v2);const A=a==null?null:a*k,B=b==null?null:b*k;const eps=1e-9*Math.max(1,Math.abs(A||0));
  switch(rule.op){case 'gt':return A!=null&&x>A;case 'gte':return A!=null&&x>=A-eps;case 'lt':return A!=null&&x<A;case 'lte':return A!=null&&x<=A+eps;
    case 'between':return A!=null&&B!=null&&x>=Math.min(A,B)-eps&&x<=Math.max(A,B)+eps;case 'notbetween':return A!=null&&B!=null&&(x<Math.min(A,B)-eps||x>Math.max(A,B)+eps);
    case 'eq':return A!=null&&Math.abs(x-A)<=eps;case 'ne':return A!=null&&Math.abs(x-A)>eps;
    case 'top':{const N=Math.max(1,Math.round(a||10));return x>=st.sorted[Math.max(0,st.n-N)];}
    case 'bottom':{const N=Math.max(1,Math.round(a||10));return x<=st.sorted[Math.min(st.n,N)-1];}
    case 'toppct':{const N=Math.max(1,Math.ceil(st.n*(a||10)/100));return x>=st.sorted[Math.max(0,st.n-N)];}
    case 'bottompct':{const N=Math.max(1,Math.ceil(st.n*(a||10)/100));return x<=st.sorted[Math.min(st.n,N)-1];}
    case 'aboveavg':return x>st.avg;case 'belowavg':return x<st.avg;}
  return false;}
function cfFmt(f){f=f||{};const p=CF_FMTS[f.preset||'red'];if(f.preset==='custom'||!p)return{bg:f.bg||'',fg:f.fg||'',bold:!!f.bold};return p;}
function cfApply(rule,x,st,k,out){
  if(rule.type==='scale'){if(out.bg)return;const cs=rule.colors||CF_SCALES[0][1];let col;
    if(cs[1]){if(x<=st.med){const t=st.med>st.min?(x-st.min)/(st.med-st.min):1;col=mixHex(cs[0],t,cs[1]);}else{const t=st.max>st.med?(x-st.med)/(st.max-st.med):1;col=mixHex(cs[1],t,cs[2]);}}
    else{const t=st.max>st.min?(x-st.min)/(st.max-st.min):1;col=mixHex(cs[0],t,cs[2]);}
    out.bg=col;if(!out.fg)out.fg=autoText(col);}
  else if(rule.type==='bar'){if(out.bar)return;out.bar={w:Math.min(1,Math.abs(x)/st.maxAbs),color:x<0?(rule.negColor||'#e0464e'):(rule.color||'#5a8ac6')};if(rule.hideVal)out.hide=true;}
  else if(rule.type==='icon'){if(out.icon)return;let lvl;
    if(rule.th==='num'){const a=cfNum(rule.t1),b=cfNum(rule.t2);lvl=a!=null&&x>=a*k?0:b!=null&&x>=b*k?1:2;}
    else{const t=st.max>st.min?(x-st.min)/(st.max-st.min)*100:100;const t1=cfNum(rule.t1)??67,t2=cfNum(rule.t2)??33;lvl=t>=t1?0:t>=t2?1:2;}
    if(rule.reverse)lvl=2-lvl;const set=ICONSETS[rule.set||'arrows'];out.icon={ch:set.ch[lvl],color:set.col[lvl]};if(rule.iconOnly)out.hide=true;}
  else if(rule.type==='rule'){if(cfMatch(rule,x,st,k)){const f=cfFmt(rule.fmt);if(f.bg&&!out.bg)out.bg=f.bg;if(f.fg&&!out.fg)out.fg=f.fg;if(f.bold)out.bold=true;}}
}
/* Tablo için kural hazırlığı: her kuralın kapsadığı hücrelerden istatistik çıkarır */
function cfPrepare(P,rows,vcols){
  const rules=(S.cf||[]).filter(r=>r&&r.on!==false);if(!rules.length)return null;
  const prep=rules.map(rule=>{
    const inCol=c=>(!rule.vf||rule.vf==='*'||vkey(P.vals[c.j])===rule.vf)&&(!c.tot||rule.totals);
    const inRow=r=>r.kind==='leaf'||r.kind==='col'||(!!rule.totals&&(r.kind==='sub'||r.kind==='gt'));
    const groups=new Map();
    rows.forEach(r=>{if(!inRow(r))return;vcols.forEach((c,ci)=>{if(!inCol(c))return;const x=P.val(r.rid,c.ck,c.j);if(x==null||!isFinite(x))return;
      const g=rule.percol?ci:0;if(!groups.has(g))groups.set(g,[]);groups.get(g).push(x);});});
    const stats=new Map();groups.forEach((a,g)=>stats.set(g,cfStats(a)));
    return{rule,inCol,inRow,stats};});
  return(r,c,ci,x)=>{if(x==null||!isFinite(x))return null;const out={};
    for(const p of prep){if(!p.inRow(r)||!p.inCol(c))continue;const st=p.stats.get(p.rule.percol?ci:0);if(!st)continue;
      const pv=P.vals[c.j];cfApply(p.rule,x,st,isPct(pv)?0.01:1,out);}
    return Object.keys(out).length?out:null;};
}
function cfCellStyle(fx){const st=[];if(fx.bg)st.push('background-color:'+fx.bg);if(fx.fg)st.push('color:'+fx.fg);if(fx.bold)st.push('font-weight:700');
  if(fx.bar){const pc=(fx.bar.w*100).toFixed(1);st.push(`background-image:linear-gradient(90deg,${hexA(fx.bar.color,.6)} 0,${hexA(fx.bar.color,.6)} ${pc}%,transparent ${pc}%)`);}
  return st.join(';');}
function cfSummary(rule,P){
  const vals=(P?P.vals:S.vals.map(v=>({show:'v',...v})));const tv=!rule.vf||rule.vf==='*'?'Tüm değer alanları':(vals.find(v=>vkey(v)===rule.vf)?valName(vals.find(v=>vkey(v)===rule.vf)):'(alan yok)');
  let d='';
  if(rule.type==='scale'){const sc=CF_SCALES.find(x=>x[1].join()===(rule.colors||[]).join());d='Renk ölçeği — '+(sc?sc[0]:'özel renkler');}
  else if(rule.type==='bar')d='Veri çubuğu'+(rule.hideVal?' (yalnızca çubuk)':'');
  else if(rule.type==='icon')d='Simge kümesi — '+(ICONSETS[rule.set||'arrows'].ad)+(rule.th==='num'?` (≥ ${rule.t1} / ≥ ${rule.t2})`:'');
  else{const op=rule.op||'gt';d=CF_OPS[op]+(['top','bottom'].includes(op)?' '+(rule.v||10):['toppct','bottompct'].includes(op)?' %'+(rule.v||10):['aboveavg','belowavg'].includes(op)?'':(' '+(rule.v??'')+(['between','notbetween'].includes(op)?' – '+(rule.v2??''):'')))+' → '+(CF_FMTS[(rule.fmt||{}).preset||'red']||{ad:''}).ad;}
  return{d,t:tv+(rule.percol?' · sütun bazında':'')+(rule.totals?' · toplamlar dahil':'')};
}
function cfSwatch(rule){
  const vals=[1,2,3,4,5];const st=cfStats(vals);
  return '<span class="cfsw">'+vals.map(x=>{const o={};cfApply(rule.type==='rule'?{...rule,op:rule.op==='aboveavg'||rule.op==='belowavg'?rule.op:'aboveavg'}:rule,x,st,1,o);
    return `<span style="${cfCellStyle(o)}">${o.icon?`<b style="color:${o.icon.color}">${o.icon.ch}</b>`:''}</span>`;}).join('')+'</span>';
}
function cfTargetValues(rule){
  if(!S.data.length)return[];const P=compute();const vcols=[];const cks=P.hasC?P.colKeys.map(p=>p.join(SEP)):[''];
  cks.forEach(ck=>P.vals.forEach((v,j)=>vcols.push({ck,j})));
  const out=[];for(const r of P.dataRows)for(const c of vcols){if(rule.vf&&rule.vf!=='*'&&vkey(P.vals[c.j])!==rule.vf)continue;const x=P.val(r.rid,c.ck,c.j);if(x!=null&&isFinite(x))out.push({x,v:P.vals[c.j]});}
  return out;
}
function openCF(){
  const P=S.data.length?compute():null;
  const list=(S.cf||[]).map((r,i)=>{const sm=cfSummary(r,P);
    return `<div class="cfrow${r.on===false?' off':''}"><input type="checkbox" data-cfon="${i}"${r.on!==false?' checked':''} title="Etkin / devre dışı">${cfSwatch(r)}
      <div class="cfd"><b title="${esc(sm.d)}">${esc(sm.d)}</b><small>${esc(sm.t)}</small></div>
      <button class="btn ghost" data-cfup="${i}" title="Önceliği artır"${i===0?' disabled':''}>↑</button><button class="btn ghost" data-cfdn="${i}" title="Önceliği azalt"${i===S.cf.length-1?' disabled':''}>↓</button>
      <button class="btn" data-cfed="${i}">Düzenle</button><button class="btn ghost" data-cfdel="${i}" title="Sil">Sil</button></div>`;}).join('');
  openModal('Koşullu biçimlendirme',`
    <div class="small">${hq('kosullu','Koşullu biçimlendirme')} Kurallar tablodaki değer hücrelerine uygulanır. Birden fazla kural aynı özelliği (ör. dolgu rengi) değiştiriyorsa <b>listede üstte olan</b> geçerlidir. Veri çubuğu ve simge, renkle birlikte kullanılabilir.</div>
    ${list?`<div class="cflist">${list}</div>`:'<div class="small" style="margin-top:12px">Henüz kural yok. Aşağıdan bir tür seçerek başlayın.</div>'}
    <div class="fl" style="margin-top:16px">Yeni kural</div>
    <div class="cfnew">
      <button data-cfnew="scale"><b>Renk ölçeği</b><small>Değerleri küçükten büyüğe renk geçişiyle gösterir.</small></button>
      <button data-cfnew="bar"><b>Veri çubuğu</b><small>Hücre içinde değerle orantılı çubuk.</small></button>
      <button data-cfnew="icon"><b>Simge kümesi</b><small>Oklar, trafik ışıkları, işaretler…</small></button>
      <button data-cfnew="rule"><b>Hücre kuralı</b><small>Büyüktür, arasında, ilk 10, ortalamanın üstü…</small></button>
    </div>
    <div class="frow" style="justify-content:flex-end;margin-top:16px">${list?'<button class="btn" data-id="cfClear" style="margin-right:auto">Tüm kuralları kaldır</button>':''}<button class="btn pri" data-close>Kapat</button></div>`);
  const mb=$('[data-id=mBody]');
  mb.addEventListener('change',e=>{const i=e.target.dataset.cfon;if(i==null)return;S.cf[+i].on=e.target.checked;renderMain();openCF();});
  mb.addEventListener('click',e=>{const b=e.target.closest('button');if(!b)return;
    if(b.dataset.cfnew){openCFEditor(null,b.dataset.cfnew);return;}
    if(b.dataset.cfed!=null){openCFEditor(+b.dataset.cfed);return;}
    if(b.dataset.cfdel!=null){S.cf.splice(+b.dataset.cfdel,1);renderMain();openCF();return;}
    if(b.dataset.cfup!=null){const i=+b.dataset.cfup;[S.cf[i-1],S.cf[i]]=[S.cf[i],S.cf[i-1]];renderMain();openCF();return;}
    if(b.dataset.cfdn!=null){const i=+b.dataset.cfdn;[S.cf[i+1],S.cf[i]]=[S.cf[i],S.cf[i+1]];renderMain();openCF();return;}
    if(idOf(b)==='cfClear'){S.cf=[];renderMain();openCF();}});
}
function openCFEditor(idx,type){
  const isNew=idx==null;
  const base={scale:{colors:CF_SCALES[0][1].slice()},bar:{color:'#5a8ac6',negColor:'#e0464e'},icon:{set:'arrows',th:'pct',t1:67,t2:33},rule:{op:'gt',v:'',v2:'',fmt:{preset:'red'}}};
  const r=isNew?{id:uid(),on:true,type,vf:'*',percol:false,totals:false,...clone(base[type])}:clone(S.cf[idx]);
  const vals=S.vals.length?S.vals.map(v=>({show:'v',...v})):[{f:COUNT_F,agg:'count',show:'v'}];
  const draw=()=>{
    const pctNote=r.vf&&r.vf!=='*'&&vals.find(v=>vkey(v)===r.vf&&isPct(v))?'<div class="small">Bu alan yüzde olarak gösteriliyor; eşikleri yüzde olarak girin (ör. 25).</div>':'';
    let h=`<div class="wtypes">${Object.keys(CF_TYPES).map(t=>`<button data-cft="${t}" class="${r.type===t?'on':''}">${CF_TYPES[t]}</button>`).join('')}</div>
      <div class="wrow"><span>Uygulanacak değer</span><select class="inp" data-cfk="vf"><option value="*">Tüm değer alanları</option>${vals.map(v=>`<option value="${esc(vkey(v))}"${vkey(v)===r.vf?' selected':''}>${esc(valName(v))}</option>`).join('')}</select></div>
      <div class="wrow"><span>Kapsam</span><div class="cbs"><label><input type="checkbox" data-cfk="percol"${r.percol?' checked':''}> Her sütunu ayrı değerlendir</label><label><input type="checkbox" data-cfk="totals"${r.totals?' checked':''}> Toplam ve ara toplamlara da uygula</label></div></div>`;
    if(r.type==='scale'){
      h+=`<div class="wsec"><h4>Renkler</h4><div class="cfopts">${CF_SCALES.map(([n,c],i)=>`<button data-cfscale="${i}" class="${(r.colors||[]).join()===c.join()?'on':''}">${[c[0],c[1]||mixHex(c[0],.5,c[2]),c[2]].map(x=>`<i style="background:${x}"></i>`).join('')}${esc(n)}</button>`).join('')}</div>
        <div class="wrow"><span>En düşük</span><input type="color" data-cfc="0" value="${r.colors[0]}"></div>
        <div class="wrow"><span>Orta (medyan)</span><div class="wrow2"><label class="small"><input type="checkbox" data-cfmid${r.colors[1]?' checked':''}> 3 renkli</label>${r.colors[1]?`<input type="color" data-cfc="1" value="${r.colors[1]}">`:''}</div></div>
        <div class="wrow"><span>En yüksek</span><input type="color" data-cfc="2" value="${r.colors[2]}"></div></div>`;
    }else if(r.type==='bar'){
      h+=`<div class="wsec"><h4>Çubuk</h4><div class="wrow"><span>Renk</span><input type="color" data-cfk="color" value="${r.color||'#5a8ac6'}"></div>
        <div class="wrow"><span>Negatif renk</span><input type="color" data-cfk="negColor" value="${r.negColor||'#e0464e'}"></div>
        <div class="wrow"><span>Seçenek</span><label class="small"><input type="checkbox" data-cfk="hideVal"${r.hideVal?' checked':''}> Yalnızca çubuğu göster (sayıyı gizle)</label></div>
        <div class="small">Çubuk uzunluğu, kapsamdaki en büyük mutlak değere göre ölçeklenir.</div></div>`;
    }else if(r.type==='icon'){
      h+=`<div class="wsec"><h4>Simgeler</h4><div class="cfopts">${Object.keys(ICONSETS).map(k=>`<button data-cfset="${k}" class="${(r.set||'arrows')===k?'on':''}">${ICONSETS[k].ch.map((c,i)=>`<b style="color:${ICONSETS[k].col[i]}">${c}</b>`).join('')} ${esc(ICONSETS[k].ad)}</button>`).join('')}</div>
        <div class="wrow"><span>Eşik türü</span><select class="inp" data-cfk="th">${optList([['pct','Aralığın yüzdesi (en düşük = 0, en yüksek = 100)'],['num','Sayı']],r.th||'pct')}</select></div>
        <div class="wrow"><span>${ICONSETS[r.set||'arrows'].ch[0]} şu değer ve üstü</span><input class="inp" data-cfk="t1" value="${esc(r.t1??'')}"></div>
        <div class="wrow"><span>${ICONSETS[r.set||'arrows'].ch[1]} şu değer ve üstü</span><input class="inp" data-cfk="t2" value="${esc(r.t2??'')}"></div>
        <div class="wrow"><span>${ICONSETS[r.set||'arrows'].ch[2]}</span><span class="small">diğer değerler</span></div>
        <div class="wrow"><span>Seçenekler</span><div class="cbs"><label><input type="checkbox" data-cfk="reverse"${r.reverse?' checked':''}> Simge sırasını ters çevir (düşük iyi)</label><label><input type="checkbox" data-cfk="iconOnly"${r.iconOnly?' checked':''}> Yalnızca simgeyi göster</label></div></div>${pctNote}</div>`;
    }else{const op=r.op||'gt';const two=op==='between'||op==='notbetween',none=op==='aboveavg'||op==='belowavg',nn=['top','bottom','toppct','bottompct'].includes(op);const f=r.fmt=r.fmt||{preset:'red'};
      h+=`<div class="wsec"><h4>Koşul</h4><div class="wrow"><span>Hücre değeri</span><select class="inp" data-cfk="op">${optList(Object.entries(CF_OPS),op)}</select></div>
        ${none?'':`<div class="wrow"><span>${nn?(op.includes('pct')?'Yüzde (N)':'Adet (N)'):'Değer'}</span><div class="wrow2"><input class="inp" data-cfk="v" value="${esc(r.v??'')}" placeholder="${nn?'10':'ör. 1.000.000'}">${two?`<span class="small">ile</span><input class="inp" data-cfk="v2" value="${esc(r.v2??'')}">`:''}</div></div>`}${pctNote}</div>
        <div class="wsec"><h4>Biçim</h4><div class="wrow"><span>Hazır biçim</span><select class="inp" data-cff="preset">${optList(Object.entries(CF_FMTS).map(([k,x])=>[k,x.ad]),f.preset||'red')}</select></div>
        ${f.preset==='custom'?`<div class="wrow"><span>Dolgu / metin</span><div class="wrow2"><label class="small"><input type="checkbox" data-cffon="bg"${f.bg?' checked':''}> Dolgu</label><input type="color" data-cff="bg" value="${f.bg||'#ffeb9c'}"><label class="small"><input type="checkbox" data-cffon="fg"${f.fg?' checked':''}> Metin</label><input type="color" data-cff="fg" value="${f.fg||'#9c0006'}"></div></div>
          <div class="wrow"><span>Yazı</span><label class="small"><input type="checkbox" data-cff="bold"${f.bold?' checked':''}> Kalın</label></div>`:''}</div>`;
    }
    h+=`<div class="wsec"><h4>Önizleme (tablodaki değerlerle)</h4><div class="cfprev" data-id="cfPrev"></div></div>
      <div class="frow" style="justify-content:flex-end;margin-top:14px"><button class="btn" data-id="cfBack" style="margin-right:auto">← Kural listesi</button><button class="btn" data-close>İptal</button><button class="btn pri" data-id="cfSave">${isNew?'Kuralı ekle':'Kaydet'}</button></div>`;
    $('[data-id=mBody]').innerHTML=h;preview();};
  const preview=()=>{const box=$('[data-id=cfPrev]');if(!box)return;const tv=cfTargetValues(r);
    if(!tv.length){box.innerHTML='<div class="small" style="text-align:left">Önizleme için tabloda değer olmalı.</div>';return;}
    const xs=tv.map(t=>t.x);const st=cfStats(xs);const s=st.sorted;const pick=[0,.1,.25,.5,.75,.9,1].map(q=>s[Math.min(s.length-1,Math.round(q*(s.length-1)))]);
    const pv=tv[0].v;const k=isPct(pv)?0.01:1;
    box.innerHTML=pick.map(x=>{const o={};cfApply(r,x,st,k,o);const txt=fmtVal(x,pv);
      return `<div style="${cfCellStyle(o)}">${o.icon?`<span class="cfi" style="color:${o.icon.color}">${o.icon.ch}</span>`:''}${o.hide?'<span class="cfh">'+esc(txt)+'</span>':esc(txt)}</div>`;}).join('');};
  const read=()=>{$$('[data-cfk]',$('[data-id=mBody]')).forEach(el=>{r[el.dataset.cfk]=el.type==='checkbox'?el.checked:el.value;});
    $$('[data-cfc]',$('[data-id=mBody]')).forEach(el=>{r.colors[+el.dataset.cfc]=el.value;});
    if(r.type==='rule'){const f=r.fmt=r.fmt||{};const pre=$('[data-cff=preset]');if(pre)f.preset=pre.value;
      if(f.preset==='custom'){const on=k=>{const c=$(`[data-cffon=${k}]`);return c&&c.checked;};f.bg=on('bg')?$('[data-cff=bg]').value:'';f.fg=on('fg')?$('[data-cff=fg]').value:'';const bd=$('[data-cff=bold]');f.bold=!!(bd&&bd.checked);}}};
  openModal(isNew?'Yeni kural: '+CF_TYPES[type]:'Kuralı düzenle',`<div data-id="cfEd"></div>`,'sm');
  draw();
  const mb=$('[data-id=mBody]');
  mb.addEventListener('input',e=>{if(e.target.matches('input[type=text],input:not([type]),input[type=color]')){read();preview();}});
  mb.addEventListener('change',e=>{const el=e.target;
    if(el.hasAttribute('data-cfmid')){read();r.colors[1]=el.checked?(r.colors[1]||'#ffeb84'):'';draw();return;}
    read();if(['op','th','vf'].includes(el.dataset.cfk)||el.dataset.cff==='preset')draw();else preview();});
  mb.addEventListener('click',e=>{const b=e.target.closest('button');if(!b)return;
    if(b.dataset.cft){read();const t=b.dataset.cft;if(t!==r.type){Object.assign(r,{type:t},clone(base[t]));}draw();return;}
    if(b.dataset.cfscale!=null){r.colors=CF_SCALES[+b.dataset.cfscale][1].slice();draw();return;}
    if(b.dataset.cfset){read();r.set=b.dataset.cfset;draw();return;}
    if(idOf(b)==='cfBack'){openCF();return;}
    if(idOf(b)==='cfSave'){read();S.cf=S.cf||[];if(isNew)S.cf.push(r);else S.cf[idx]=r;if(S.view!=='table')S.view='table';render();openCF();toast(isNew?'Kural eklendi.':'Kural güncellendi.');}});
}
$('[data-id=bCF]').onclick=()=>{if(!S.data.length){toast('Önce veri yükleyin.');return;}openCF();};

$('[data-id=bSrc]').onclick=()=>openSource('file');
$('[data-id=bCalc]').onclick=()=>openCalc();
$('[data-id=bTheme]').onclick=e=>themeMenu(e.currentTarget);
$('[data-id=bHelp]').onclick=()=>openHelp('baslangic');
$('[data-id=bPanel]').onclick=()=>setPanel(!PANEL);

/* ============================== Raporlar ============================== */
const LOCAL_STORE={
  list(){let a;try{a=JSON.parse(localStorage.getItem(LS_REPS)||'[]');}catch(e){throw new Error('Tarayıcı depolaması kullanılamıyor');}return Array.isArray(a)?a:[];},
  save(v){const a=this.list();const k=a.findIndex(x=>x.name===v.name);if(k>-1)a[k]=v;else a.unshift(v);localStorage.setItem(LS_REPS,JSON.stringify(a));},
  remove(name){localStorage.setItem(LS_REPS,JSON.stringify(this.list().filter(x=>x.name!==name)));}
};
let STORE=LOCAL_STORE;
const fire=(ev,arg)=>{if(typeof emit==='function')emit(ev,arg);};
async function listViews(){try{const a=await STORE.list();return Array.isArray(a)?a:[];}catch(e){toast('Görünümler okunamadı: '+(e.message||e),4500);return[];}}
function curReport(name){return JSON.parse(JSON.stringify({name,ds:S.name,saved:new Date().toISOString(),calcs:S.calc.map(normCalc),rows:S.rows,cols:S.cols,vals:S.vals,filters:S.filters,
  view:S.view,chart:S.chart,opts:S.opts,design:S.design,cf:S.cf,collapsed:[...S.collapsed],hidden:[...S.hidden]}));}
async function saveViewAs(name,isDefault){
  name=String(name||'').trim();if(!name)throw new Error('Görünüm için bir ad girin.');
  const v=curReport(name);v.default=!!isDefault;
  if(isDefault){for(const x of await listViews())if(x.default&&x.name!==name){x.default=false;await STORE.save(x);}}
  else{const old=(await listViews()).find(x=>x.name===name);if(old&&old.default&&isDefault===undefined)v.default=true;}
  await STORE.save(v);S.curView=name;renderStatus();fire('viewSaved',v);return v;
}
async function deleteView(name){await STORE.remove(name);if(S.curView===name)S.curView=null;renderStatus();fire('viewDeleted',name);}
async function setDefaultView(name){for(const x of await listViews()){const d=x.name===name;if(!!x.default!==d){x.default=d;await STORE.save(x);}}}
function applyReport(r,quiet){
  if(!r)return;
  if(!S.data.length){toast('Önce bu görünüme uygun bir veri kaynağı yükleyin.');return;}
  let cerr=[];if(Array.isArray(r.calcs)){const names=new Set(r.calcs.map(c=>c.name));S.calc=[...S.calc.filter(c=>!names.has(c.name)),...r.calcs.map(normCalc)];cerr=applyCalcs();}
  const miss=new Set();const ok=f=>{const g=!!fieldOf(f);if(!g)miss.add(f);return g;};
  const keep=a=>(a||[]).filter(it=>ok(it.f)).map(x=>({...x}));
  S.rows=keep(r.rows);S.cols=keep(r.cols);S.vals=keep(r.vals);S.filt=[];
  S.filters={};for(const k in r.filters||{})if(ok(k))S.filters[k]=r.filters[k];
  S.vals.forEach(v=>{const fd=fieldOf(v.f);if(!AGG_BY_TYPE[fd.type].includes(v.agg))v.agg=defAgg(fd);});
  for(const z of ['rows','cols'])S[z].forEach(it=>{if(fieldOf(it.f).type==='date')it.grp=it.grp||'ym';});
  S.view=r.view||'table';S.chart=r.chart||'bar';S.opts={...S.opts,...(r.opts||{})};S.design=r.design?JSON.parse(JSON.stringify(r.design)):{};S.cf=Array.isArray(r.cf)?JSON.parse(JSON.stringify(r.cf)):[];
  S.collapsed=new Set(r.collapsed||[]);S.hidden=new Set(r.hidden||[]);S.curView=r.name||null;
  if(cerr.length)setTimeout(()=>toast('Hesaplanan alanlarda sorun var: '+cerr.join(' · '),7000),2600);
  closeModal();render();fire('viewApplied',r.name||null);
  if(miss.size)toast('Bu veride bulunmayan alanlar atlandı: '+[...miss].join(', '),5000);
  else toast(quiet?`Varsayılan görünüm uygulandı: "${r.name}"`:`"${r.name||'Görünüm'}" açıldı.`,2500);
}
async function maybeDefaultView(){
  if(S.rows.length||S.cols.length||S.vals.length)return;
  if(typeof OPT!=='undefined'&&OPT.applyDefaultView===false)return;
  const d=(await listViews()).find(v=>v.default);
  if(d&&!S.rows.length&&!S.cols.length&&!S.vals.length)applyReport(d,true);
}
function resetView(){S.design={};S.cf=[];S.rows=[];S.cols=[];S.vals=[];S.filt=[];S.filters={};S.collapsed.clear();S.hidden.clear();S.curView=null;render();}
async function viewsMenu(anchor){
  const a=await listViews();
  const h=`<div class="pl" style="display:flex;align-items:center;gap:6px">Görünümler ${hq('rapor','Görünümler')}</div>`
    +pi('vsave','＋ Geçerli görünümü kaydet…')
    +(a.length?'<div class="pl">Kayıtlı görünümler</div>'+a.map((v,i)=>pi('vopen:'+i,esc(v.name)+(v.default?'<span class="vtag">varsayılan</span>':''),S.curView===v.name)).join('')
      :'<div class="small" style="padding:4px 8px 6px;max-width:250px;white-space:normal">Henüz kayıtlı görünüm yok. Düzeninizi hazırlayıp kaydedin; daha sonra tek tıkla geri getirin.</div>')
    +'<hr>'+pi('vman','Görünümleri yönet…')+pi('vreset','Görünümü sıfırla (tüm alanları kaldır)');
  openPop(anchor,h,act=>{closePop();const[k,i]=act.split(':');
    if(k==='vsave')openSaveView();else if(k==='vopen')applyReport(a[+i]);else if(k==='vman')openViews();
    else if(k==='vreset'){resetView();toast('Görünüm sıfırlandı.');}});
}
async function openSaveView(){
  if(!S.data.length){toast('Önce veri yükleyip bir düzen oluşturun.');return;}
  if(!S.rows.length&&!S.cols.length&&!S.vals.length&&!Object.keys(S.filters).length){toast('Kaydedilecek bir düzen yok; önce alanları yerleştirin.');return;}
  const a=await listViews();const curDef=(a.find(v=>v.name===S.curView)||{}).default;
  const dlid='pvsdl'+Math.random().toString(36).slice(2);
  openModal('Görünümü kaydet',`
    <div class="small">${hq('rapor','Görünümler')} Görünüm yalnızca <b>düzeni</b> saklar; <b>veri kaydedilmez</b>. Saklananlar: satır ve sütun alanları, değerler ve özetleme türleri, filtreler, hesaplanan alanlar, sıralama ve tarih gruplama, daraltılmış gruplar, tablo/grafik seçimi ve seçenekleri.</div>
    <span class="fl">Görünüm adı</span>
    <input class="inp" data-id="vName" list="${dlid}" value="${esc(S.curView||'')}" placeholder="ör. Bölge bazında yıllık satış"><datalist id="${dlid}">${a.map(v=>`<option value="${esc(v.name)}">`).join('')}</datalist>
    <label style="display:flex;gap:7px;align-items:center;margin-top:12px;cursor:pointer"><input type="checkbox" data-id="vDef"${curDef?' checked':''}> Varsayılan görünüm olsun <span class="small">(düzen boşken veri yüklenince otomatik uygulanır)</span></label>
    <div data-id="vMsg" class="small" style="margin-top:10px;min-height:16px"></div>
    <div class="frow" style="justify-content:flex-end;margin-top:12px"><button class="btn" data-close>İptal</button><button class="btn pri" data-id="vSave">Kaydet</button></div>`,'sm');
  const upd=()=>{const n=$('[data-id=vName]').value.trim();$('[data-id=vMsg]').textContent=a.some(v=>v.name===n)?'Bu adda bir görünüm var; üzerine yazılacak.':'';$('[data-id=vMsg]').style.color='';};
  $('[data-id=vName]').addEventListener('input',upd);upd();
  $('[data-id=vName]').addEventListener('keydown',e=>{if(e.key==='Enter')$('[data-id=vSave]').click();});
  $('[data-id=vSave]').onclick=async()=>{const n=$('[data-id=vName]').value.trim();if(!n){$('[data-id=vMsg]').textContent='Bir ad girin.';$('[data-id=vMsg]').style.color='var(--danger)';return;}
    try{await saveViewAs(n,$('[data-id=vDef]').checked);closeModal();toast(`"${n}" görünümü kaydedildi.`);}
    catch(e){$('[data-id=vMsg]').textContent='Kaydedilemedi: '+(e.message||e);$('[data-id=vMsg]').style.color='var(--danger)';}};
  setTimeout(()=>{const el=$('[data-id=vName]');el.focus();el.select();},30);
}
async function openViews(){
  const a=await listViews();
  const list=a.length?'<div class="replist">'+a.map((r,i)=>`<div class="rep"><div><b>${esc(r.name)}</b>${r.default?'<span class="vtag">varsayılan</span>':''}<small>${esc(r.ds||'')} · ${new Date(r.saved).toLocaleString('tr-TR')}</small></div>
      <button class="btn pri" data-ro="${i}">Uygula</button><button class="btn" data-rdef="${i}">${r.default?'Varsayılanı kaldır':'Varsayılan yap'}</button><button class="btn" data-rd="${i}" title="Dosyaya aktar (.json)">⤓</button><button class="btn ghost" data-rx="${i}" title="Sil">Sil</button></div>`).join('')+'</div>'
    :'<div class="small" style="margin-top:12px">Henüz kayıtlı görünüm yok.</div>';
  openModal('Görünümler',`
    <div class="small">${hq('rapor','Görünümler')} Görünümler düzeni saklar, veriyi değil. Aynı alan adlarına sahip güncel bir veriyle tekrar uygulayabilirsiniz. Başka bir kişiyle paylaşmak için dosyaya aktarın.</div>
    <div class="frow" style="margin-top:12px;flex-wrap:wrap"><button class="btn pri" data-id="vNew"${S.data.length?'':' disabled'}>＋ Geçerli görünümü kaydet…</button><button class="btn" data-id="vFile"${S.data.length?'':' disabled'}>Geçerli görünümü dosyaya aktar</button><label class="btn">Dosyadan görünüm yükle<input type="file" data-id="vIn" accept=".json" hidden></label></div>
    ${list}`);
  $('[data-id=vNew]').onclick=openSaveView;
  $('[data-id=vFile]').onclick=()=>{const n=S.curView||'Görünüm';dl(new Blob([JSON.stringify(curReport(n),null,1)],{type:'application/json'}),safeName(n)+'.gorunum.json');};
  $('[data-id=vIn]').onchange=async e=>{const f=e.target.files[0];if(!f)return;try{const r=JSON.parse(await f.text());if(!r.rows&&!r.vals&&!r.cols)throw 0;applyReport(r);}catch(er){toast('Geçerli bir görünüm dosyası değil.');}};
  $('[data-id=mBody]').addEventListener('click',async e=>{const o=e.target.closest('[data-ro]'),d=e.target.closest('[data-rd]'),x=e.target.closest('[data-rx]'),df=e.target.closest('[data-rdef]');
    try{
      if(o)applyReport(a[+o.dataset.ro]);
      if(d){const r=a[+d.dataset.rd];dl(new Blob([JSON.stringify(r,null,1)],{type:'application/json'}),safeName(r.name)+'.gorunum.json');}
      if(x){await deleteView(a[+x.dataset.rx].name);openViews();}
      if(df){const r=a[+df.dataset.rdef];await setDefaultView(r.default?null:r.name);openViews();}
    }catch(er){toast('İşlem başarısız: '+(er.message||er),4500);}});
}
const openReports=openViews;
$('[data-id=bRep]').onclick=e=>viewsMenu(e.currentTarget);

/* ============================== Dışa aktarma ============================== */
let CRC;function crc32(u){if(!CRC){CRC=new Uint32Array(256);for(let n=0;n<256;n++){let c=n;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;CRC[n]=c>>>0;}}
  let c=0xFFFFFFFF;for(let i=0;i<u.length;i++)c=CRC[(c^u[i])&255]^(c>>>8);return (c^0xFFFFFFFF)>>>0;}
function zipStore(files){
  const enc=new TextEncoder();const parts=[],cd=[];let off=0;
  for(const f of files){const nm=enc.encode(f.name),data=typeof f.data==='string'?enc.encode(f.data):f.data,crc=crc32(data);
    const lh=new DataView(new ArrayBuffer(30));lh.setUint32(0,0x04034b50,true);lh.setUint16(4,20,true);lh.setUint16(6,0x0800,true);lh.setUint16(12,0x21,true);
    lh.setUint32(14,crc,true);lh.setUint32(18,data.length,true);lh.setUint32(22,data.length,true);lh.setUint16(26,nm.length,true);
    parts.push(new Uint8Array(lh.buffer),nm,data);
    const c=new DataView(new ArrayBuffer(46));c.setUint32(0,0x02014b50,true);c.setUint16(4,20,true);c.setUint16(6,20,true);c.setUint16(8,0x0800,true);c.setUint16(14,0x21,true);
    c.setUint32(16,crc,true);c.setUint32(20,data.length,true);c.setUint32(24,data.length,true);c.setUint16(28,nm.length,true);c.setUint32(42,off,true);
    cd.push(new Uint8Array(c.buffer),nm);off+=30+nm.length+data.length;}
  const cs=cd.reduce((a,b)=>a+b.length,0);const e=new DataView(new ArrayBuffer(22));e.setUint32(0,0x06054b50,true);e.setUint16(8,files.length,true);e.setUint16(10,files.length,true);e.setUint32(12,cs,true);e.setUint32(16,off,true);
  return new Blob([...parts,...cd,new Uint8Array(e.buffer)],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
}
function makeXlsx(M,sheet,boldRows){
  const x=s=>String(s).replace(/[&<>"]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c])).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,'');
  const col=i=>{let s='';i++;while(i>0){const m=(i-1)%26;s=String.fromCharCode(65+m)+s;i=Math.floor((i-1)/26);}return s;};
  const rows=M.map((r,ri)=>`<row r="${ri+1}">`+r.map((v,ci)=>{if(v==null||v==='')return '';const ref=col(ci)+(ri+1);const s=ri<boldRows?' s="1"':'';
    return typeof v==='number'&&isFinite(v)?`<c r="${ref}"${s}><v>${v}</v></c>`:`<c r="${ref}" t="inlineStr"${s}><is><t xml:space="preserve">${x(v)}</t></is></c>`;}).join('')+'</row>').join('');
  const width=Math.max(1,...M.map(r=>r.length));
  const cols='<cols>'+Array.from({length:width},(_,i)=>{const w=Math.min(50,Math.max(10,...M.slice(0,300).map(r=>String(r[i]??'').length+2)));return `<col min="${i+1}" max="${i+1}" width="${w}" customWidth="1"/>`;}).join('')+'</cols>';
  const NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main',RN='http://schemas.openxmlformats.org/officeDocument/2006/relationships',PR='http://schemas.openxmlformats.org/package/2006/relationships';
  const sn=(sheet||'Rapor').replace(/[\[\]:*?\/\\]/g,' ').slice(0,31)||'Rapor';
  return zipStore([
    {name:'[Content_Types].xml',data:`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`},
    {name:'_rels/.rels',data:`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${RN}/officeDocument" Target="xl/workbook.xml"/></Relationships>`},
    {name:'xl/workbook.xml',data:`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="${NS}" xmlns:r="${RN}"><sheets><sheet name="${x(sn)}" sheetId="1" r:id="rId1"/></sheets></workbook>`},
    {name:'xl/_rels/workbook.xml.rels',data:`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${RN}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${RN}/styles" Target="styles.xml"/></Relationships>`},
    {name:'xl/styles.xml',data:`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="${NS}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs></styleSheet>`},
    {name:'xl/worksheets/sheet1.xml',data:`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="${NS}"><sheetViews><sheetView workbookViewId="0"><pane ySplit="${boldRows}" topLeftCell="A${boldRows+1}" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>${cols}<sheetData>${rows}</sheetData></worksheet>`}
  ]);
}
function tableMatrix(tbl){
  const M=[];
  [...tbl.rows].forEach((tr,r)=>{M[r]=M[r]||[];let c=0;
    for(const cell of tr.cells){while(M[r][c]!==undefined)c++;
      const rs=cell.rowSpan||1,cs=cell.colSpan||1;
      const v=cell.tagName==='TD'&&cell.dataset.v!==''&&cell.dataset.v!==undefined?Number(cell.dataset.v):cell.textContent.replace(/[▾▸]/g,'').trim();
      for(let i=0;i<rs;i++)for(let k=0;k<cs;k++){M[r+i]=M[r+i]||[];M[r+i][c+k]=k===0&&(i===0||cell.tagName==='TH')?v:'';}
      c+=cs;}
  });
  return M.map(r=>Array.from(r,v=>v===undefined?'':v));
}
function currentTableMatrix(){
  if(!S.rows.length&&!S.cols.length&&!S.vals.length)return null;
  const P=compute();const T=tableHTML(P,1e9);const d=document.createElement('div');d.innerHTML=T.html;
  return{M:tableMatrix(d.firstChild),head:d.querySelectorAll('thead tr').length};
}
function exportRecs(recs,suffix){
  const M=[S.fields.map(f=>f.name),...recs.map(r=>S.fields.map(f=>{const v=r[f.i];return v==null?'':f.type==='date'?fmtDate(v):v;}))];
  dl(makeXlsx(M,suffix,1),safeName(S.name+' - '+suffix)+'.xlsx');
}
function svgForExport(){if(S.view!=='chart'||!LASTP||!LASTP.svg){toast('Önce Grafik görünümüne geçin.');return null;}return LASTP.svg;}
function openExport(anchor){
  if(!S.data.length)return;
  const h=`<div class="pl" style="display:flex;align-items:center;gap:6px">Tablo ${hq('disa','Dışa aktarma')}</div>${pi('xlsx','Pivot tabloyu Excel\'e aktar (.xlsx)')}${pi('csv','Pivot tabloyu CSV\'ye aktar')}
    <div class="pl">Grafik</div>${pi('png','Grafiği PNG olarak indir')}${pi('svg','Grafiği SVG olarak indir')}
    <div class="pl">Veri</div>${pi('raw','Filtrelenmiş ham veriyi Excel\'e aktar')}`;
  openPop(anchor,h,act=>{closePop();doExport(act);});
}
async function doExport(act){const base=safeName(S.name||'rapor');
    if(act==='xlsx'||act==='csv'){const t=currentTableMatrix();if(!t){toast('Önce bir rapor oluşturun.');return;}
      if(act==='xlsx')dl(makeXlsx(t.M,'Pivot',t.head),base+' - pivot.xlsx');
      else{const q=v=>{if(typeof v==='number')return String(v).replace('.',',');const s=String(v);return /[;"\n]/.test(s)?'"'+s.replace(/"/g,'""')+'"':s;};
        dl(new Blob(['﻿'+t.M.map(r=>r.map(q).join(';')).join('\r\n')],{type:'text/csv;charset=utf-8'}),base+' - pivot.csv');}}
    else if(act==='svg'){const s=svgForExport();if(s)dl(new Blob([s],{type:'image/svg+xml'}),base+' - grafik.svg');}
    else if(act==='png'){const s=svgForExport();if(!s)return;const img=new Image();const url=URL.createObjectURL(new Blob([s],{type:'image/svg+xml'}));
      img.onload=()=>{const c=document.createElement('canvas');c.width=img.width*2;c.height=img.height*2;const g=c.getContext('2d');g.scale(2,2);g.fillStyle='#fff';g.fillRect(0,0,img.width,img.height);g.drawImage(img,0,0);URL.revokeObjectURL(url);c.toBlob(b=>dl(b,base+' - grafik.png'),'image/png');};
      img.onerror=()=>toast('PNG oluşturulamadı; SVG olarak indirmeyi deneyin.');img.src=url;}
    else if(act==='raw'){exportRecs(S.data.filter(compileFilters()),'veri');}
}
$('[data-id=bExp]').onclick=e=>openExport(e.currentTarget);



/* ============================== Genel API ============================== */
function normCF(r){r=clone(r||{});if(!CF_TYPES[r.type])throw new Error('PivotStudyo: koşullu biçim türü "'+r.type+'" geçersiz. Geçerli: '+Object.keys(CF_TYPES).join(', '));
  r.id=r.id||uid();r.on=r.on!==false;
  if(r.value!==undefined&&r.vf===undefined){const v=r.value;r.vf=typeof v==='string'&&v.includes('|')?v:(v&&typeof v==='object'?vkey({show:'v',...v}):'*');delete r.value;}
  r.vf=r.vf||'*';
  if(r.type==='scale'){if(typeof r.colors==='string'){const i={'yuksek-iyi':0,'dusuk-iyi':1,'beyaz-yesil':2,'beyaz-kirmizi':3,'mavi-beyaz-kirmizi':4,'beyaz-mavi':5}[r.colors];r.colors=CF_SCALES[i??0][1].slice();}r.colors=r.colors||CF_SCALES[0][1].slice();if(r.colors.length===2)r.colors=[r.colors[0],'',r.colors[1]];}
  if(r.type==='icon'){r.set=r.set||'arrows';r.th=r.th||'pct';if(r.t1==null)r.t1=r.th==='pct'?67:'';if(r.t2==null)r.t2=r.th==='pct'?33:'';}
  if(r.type==='rule'){r.op=r.op||'gt';if(!CF_OPS[r.op])throw new Error('PivotStudyo: geçersiz kural işleci "'+r.op+'". Geçerli: '+Object.keys(CF_OPS).join(', '));
    if(typeof r.fmt==='string')r.fmt={preset:r.fmt};r.fmt=r.fmt||{preset:'red'};if((r.fmt.bg||r.fmt.fg||r.fmt.bold)&&!r.fmt.preset)r.fmt.preset='custom';
    if(r.value1!=null&&r.v==null)r.v=r.value1;if(r.value2!=null&&r.v2==null)r.v2=r.value2;r.v=r.v==null?'':String(r.v);r.v2=r.v2==null?'':String(r.v2);}
  return r;}
function calcWarn(errs){if(errs&&errs.length){toast('Hesaplanan alanlarda sorun var: '+errs.join(' · '),7000);emit('error',new Error(errs.join('\n')));}}
function calcList(){return S.calc.map(c=>({...normCalc(c),error:c.err||null}));}
function toObj(r){const o={};S.fields.forEach(f=>{o[f.name]=r[f.i];});return o;}
function emit(ev,arg){let res;
  for(const f of (HANDLERS[ev]||[])){try{if(f(arg,api)===false)res=false;}catch(e){console.error(e);}}
  const h=OPT['on'+ev[0].toUpperCase()+ev.slice(1)];
  if(typeof h==='function'){try{if(h(arg,api)===false)res=false;}catch(e){console.error(e);}}
  return res;}
let lastLayout='';
function emitChange(){if(!ROOT.isConnected)return;const l=getLayout();const s=JSON.stringify(l);if(s!==lastLayout){lastLayout=s;emit('change',l);}}
function getLayout(){return JSON.parse(JSON.stringify({calcs:S.calc.map(normCalc),rows:S.rows,cols:S.cols,vals:S.vals,filters:S.filters,view:S.view,chart:S.chart,opts:S.opts,design:S.design,cf:S.cf,collapsed:[...S.collapsed],hidden:[...S.hidden]}));}
function normFilter(x){
  if(x==null)return null;if(x.mode)return JSON.parse(JSON.stringify(x));
  const arr=v=>(Array.isArray(v)?v:[v]).map(String);
  if(x.in!=null)return{mode:'list',in:arr(x.in)};
  if(x.ex!=null||x.exclude!=null||x.notIn!=null||x.notin!=null)return{mode:'list',ex:arr(x.ex??x.exclude??x.notIn??x.notin)};
  if(x.op){if(!COND_OPS[x.op])throw new Error('PivotStudyo: bilinmeyen filtre işleci "'+x.op+'". Geçerli: '+Object.keys(COND_OPS).join(', '));
    return{mode:'cond',op:x.op,vals:(x.values??x.vals)!=null?arr(x.values??x.vals):[],v:(x.value??x.v)!=null?String(x.value??x.v):'',v2:(x.value2??x.v2)!=null?String(x.value2??x.v2):''};}
  throw new Error('PivotStudyo: tanınmayan filtre biçimi.');}
function setLayout(l){l=l||{};
  if(Array.isArray(l.calcs)){S.calc=l.calcs.map(normCalc);if(S.data.length)calcWarn(applyCalcs());}
  const ok=f=>!S.data.length||!!fieldOf(f);
  const keep=a=>(a||[]).filter(it=>it&&it.f&&ok(it.f)).map(x=>({...x}));
  if(l.rows)S.rows=keep(l.rows).map(x=>({sort:'asc',...x}));
  if(l.cols)S.cols=keep(l.cols).map(x=>({sort:'asc',...x}));
  if(l.vals)S.vals=keep(l.vals).map(x=>({agg:'sum',show:'v',...x}));
  if(l.filters){S.filters={};for(const k in l.filters)if(ok(k)){const n=normFilter(l.filters[k]);if(n)S.filters[k]=n;}}
  if(l.view)S.view=l.view;if(l.chart)S.chart=l.chart;if(l.opts)S.opts={...S.opts,...l.opts};if(l.design)S.design=JSON.parse(JSON.stringify(l.design));if(Array.isArray(l.cf))S.cf=l.cf.map(normCF);
  if(S.data.length){
    for(const z of ['rows','cols'])S[z].forEach(it=>{const fd=fieldOf(it.f);if(fd.type==='date')it.grp=it.grp||'ym';else delete it.grp;});
    S.vals.forEach(v=>{const fd=fieldOf(v.f);if(!AGG_BY_TYPE[fd.type].includes(v.agg))v.agg=defAgg(fd);});}
  S.collapsed=new Set(Array.isArray(l.collapsed)?l.collapsed:[]);if(Array.isArray(l.hidden))S.hidden=new Set(l.hidden);
  if(l.name!==undefined)S.curView=l.name||null;
  render();return api;}
function loadData(data,o={}){
  const name=o.name||OPT.name||'Veri';
  if(typeof data==='string')loadText(name,data,o.header!==false,o.path||'');
  else if(Array.isArray(data)){
    if(!data.length)throw new Error('Veri dizisi boş.');
    if(Array.isArray(data[0]))fromRows(name,data,o.header!==false);else fromJSON(name,data,'');}
  else if(data&&Array.isArray(data.headers)&&Array.isArray(data.rows))setData(name,data.headers,data.rows,data.headers.length);
  else if(data&&typeof data==='object')fromJSON(name,data,o.path||'');
  else throw new Error('Desteklenmeyen veri biçimi.');
  return api;}
async function loadUrl(url,o={}){
  busy(true);
  try{const r=await fetch(url,{method:o.method||'GET',headers:o.headers||{},body:o.body,credentials:o.credentials||'same-origin'});
    if(!r.ok)throw new Error('Sunucu yanıtı: '+r.status+' '+r.statusText);
    loadText(o.name||OPT.name||'Veri',await r.text(),o.header!==false,o.path||'');}
  catch(e){toast('Veri alınamadı: '+(e.message||e),5000);emit('error',e);throw e;}
  finally{busy(false);}
  return api;}
function applyChrome(){
  const hide=(sel,cond)=>{const el=$(sel);if(el)el.style.display=cond?'none':'';};
  hide('header',!VIS.header);
  hide('[data-id=bSrc]',!VIS.source);hide('[data-id=bRep]',!VIS.reports);hide('[data-id=bExp]',!VIS.export);
  hide('[data-id=bTheme]',!VIS.themes);hide('[data-id=views] [data-v=pano]',!VIS.dashboard);hide('[data-id=bPin]',!VIS.dashboard);if(!VIS.dashboard&&S.view==='pano'){S.view='table';}hide('[data-id=bHelp]',!VIS.help);hide('[data-id=bPanel]',!VIS.panelButton);
  for(const el of [ROOT,LAYER]){el.classList.toggle('pvs-nohelp',!VIS.help);el.classList.toggle('pvs-nosample',!VIS.sample||!VIS.source);}
  if(PANEL!==VIS.panel)setPanel(VIS.panel);
  const t=$('.brand');if(t&&OPT.title!=null)t.lastChild.textContent=' '+OPT.title;}
function setVisible(o){o={...(o||{})};if('views' in o)o.reports=o.views;for(const k in o)if(k in VIS)VIS[k]=!!o[k];applyChrome();if(S.data.length&&!VIS.source)renderMain();emit('visibility',getVisible());return api;}
function getVisible(){VIS.panel=PANEL;return {...VIS};}
function destroy(){LISTENERS.forEach(([t,e,f])=>t.removeEventListener(e,f));try{RO.disconnect();}catch(e){}ROOT.remove();LAYER.remove();emit('destroy');}
const VIS={header:OPT.showHeader!==false,source:OPT.showSource!==false,reports:OPT.showReports!==false&&OPT.showViews!==false,export:OPT.showExport!==false,
  themes:OPT.showThemes!==false,help:OPT.showHelp!==false,dashboard:OPT.showDashboard!==false,panel:OPT.showPanel!==false,panelButton:OPT.showPanelButton!==false,sample:OPT.showSample!==false};
const api={
  setData:loadData,loadUrl,loadFile:(f,o={})=>loadFile(f,o.header!==false),loadSample:()=>{sampleData();return api;},
  getLayout,setLayout,
  setView:v=>{S.view=v;render();return api;},
  setChart:t=>{S.chart=t;S.view='chart';render();return api;},
  setOptions:o=>{S.opts={...S.opts,...o};render();return api;},
  setFieldType:(name,type)=>{const fd=S.fields.find(f=>f.name===name);if(fd)setType(fd,type);return api;},
  getFields:()=>S.fields.map(f=>({name:f.name,type:f.type})),
  getRecords:(filtered=true)=>(filtered?S.data.filter(compileFilters()):S.data).map(toObj),
  getResult:()=>{const t=currentTableMatrix();return t?{headerRows:t.head,matrix:t.M}:null;},
  exportExcel:()=>doExport('xlsx'),exportCSV:()=>doExport('csv'),exportPNG:()=>doExport('png'),exportSVG:()=>doExport('svg'),
  openSource:t=>{openSource(t||'file');return api;},openReports:()=>{openReports();return api;},
  on:(ev,fn)=>{(HANDLERS[ev]=HANDLERS[ev]||[]).push(fn);return api;},
  off:(ev,fn)=>{HANDLERS[ev]=(HANDLERS[ev]||[]).filter(f=>f!==fn);return api;},
  setVisible,getVisible,
  getDashboards:async()=>{await loadPanos();return clone({list:DB.list,cur:DB.cur});},
  setDashboards:obj=>{obj=obj||{};DB.list=clone(Array.isArray(obj)?obj:(obj.list||[]));DB.list.forEach(p=>{p.id=p.id||uid();p.widgets=(p.widgets||[]).map(w=>({id:uid(),D:{},...w}));p.slicers=p.slicers||[];p.sf=p.sf||{};});
    DB.cur=obj.cur||(DB.list[0]&&DB.list[0].id);DB.loaded=true;DB.cross=null;savePanos();if(S.view==='pano')renderMain();return api;},
  openDashboard:async idOrName=>{await loadPanos();if(idOrName!=null){const p=DB.list.find(x=>x.id===idOrName||x.name===idOrName);if(!p)throw new Error('PivotStudyo: "'+idOrName+'" adlı pano yok.');DB.cur=p.id;DB.cross=null;}
    S.view='pano';render();return api;},
  createDashboard:async(name,o)=>{await loadPanos();const p=newPano(name);if(o&&o.auto&&S.data.length)p.widgets=autoWidgets();savePanos();if(S.view==='pano')renderMain();return clone(p);},
  addWidget:async(def,idOrName)=>{await loadPanos();let p=idOrName!=null?DB.list.find(x=>x.id===idOrName||x.name===idOrName):curPano();if(!p)p=newPano(typeof idOrName==='string'?idOrName:'Pano 1');
    const w={id:uid(),type:'chart',w:6,h:4,D:{},...clone(def||{})};if(w.type==='chart'||w.type==='table'){w.L=Object.assign({rows:[],cols:[],vals:[{f:COUNT_F,agg:'count'}],filters:{},chart:'bar',max:12},w.L||{});
      if(w.L.filters){const nf2={};for(const k in w.L.filters){const n=normFilter(w.L.filters[k]);if(n)nf2[k]=n;}w.L.filters=nf2;}}
    p.widgets.push(w);savePanos();if(S.view==='pano')renderMain();return w.id;},
  removeWidget:(id)=>{for(const p of DB.list){const i=p.widgets.findIndex(w=>w.id===id);if(i>-1){p.widgets.splice(i,1);savePanos();if(S.view==='pano')renderMain();break;}}return api;},
  setDashboardEditMode:on=>{DB.edit=!!on;if(S.view==='pano')renderMain();return api;},
  exportDashboardPNG:()=>{if(S.view!=='pano')throw new Error('PivotStudyo: önce openDashboard() ile panoyu açın.');return exportPanoPNG();},
  getConditionalFormats:()=>clone(S.cf||[]),
  setConditionalFormats:rules=>{S.cf=(rules||[]).map(normCF);renderMain();return api;},
  addConditionalFormat:rule=>{const r=normCF(rule);S.cf=(S.cf||[]).concat([r]);renderMain();return r.id;},
  removeConditionalFormat:id=>{S.cf=(S.cf||[]).filter(r=>r.id!==id);renderMain();return api;},
  openConditionalFormatting:()=>{openCF();return api;},
  getDesign:()=>clone(S.design||{}),setDesign:D=>{S.design=clone(D||{});renderMain();return api;},
  setFilter:(field,flt)=>{if(flt==null)delete S.filters[field];else{if(!fieldOf(field)&&S.data.length)throw new Error('PivotStudyo: "'+field+'" adlı alan yok.');S.filters[field]=normFilter(flt);if(!filterActive(field))delete S.filters[field];}S.collapsed.clear();render();return api;},
  clearFilter:field=>{delete S.filters[field];S.collapsed.clear();render();return api;},
  clearFilters:()=>{S.filters={};S.collapsed.clear();render();return api;},
  getFilters:()=>JSON.parse(JSON.stringify(S.filters)),
  openFilter:field=>{openFilter(field);return api;},
  saveView:(name,o)=>saveViewAs(name,o&&o.default),
  applyView:async v=>{if(typeof v==='string'){const x=(await listViews()).find(y=>y.name===v);if(!x)throw new Error('PivotStudyo: "'+v+'" adlı görünüm yok.');v=x;}
    if(S.data.length)applyReport(v,false);else setLayout(v);return api;},
  getViews:()=>listViews(),
  deleteView:name=>deleteView(name).then(()=>api),
  setDefaultView:name=>setDefaultView(name).then(()=>api),
  getCurrentView:()=>({name:S.curView,...getLayout()}),
  openViews:()=>{openViews();return api;},openViewsMenu:()=>{viewsMenu($('[data-id=bRep]'));return api;},
  resetView:()=>{resetView();return api;},
  addCalculatedField:def=>{upsertCalc(def,null);return api;},
  updateCalculatedField:(name,def)=>{const c=S.calc.find(x=>x.name===name);if(!c)throw new Error('PivotStudyo: "'+name+'" adlı hesaplanan alan yok.');upsertCalc({...normCalc(c),...def},name);return api;},
  removeCalculatedField:name=>{removeCalc(name);return api;},
  getCalculatedFields:calcList,
  validateFormula:(formula,level)=>{const r=calcPreview({name:'',formula:String(formula||''),level:level==='agg'?'agg':'row',type:'auto'},'');return r.err?{valid:false,error:r.html.replace(/&quot;/g,'"').replace(/&amp;/g,'&').replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&#39;/g,"'")}:{valid:true};},
  openCalculatedField:name=>{openCalc(name);return api;},
  showPanel:on=>setVisible({panel:on!==false}),hidePanel:()=>setVisible({panel:false}),togglePanel:()=>setVisible({panel:!PANEL}),
  setTheme:name=>{if(!THEMES[name])throw new Error('PivotStudyo: bilinmeyen tema "'+name+'". Geçerli temalar: '+Object.keys(THEMES).join(', '));applyTheme(name,OPT.rememberTheme!==false);return api;},
  getTheme:()=>THEME,getThemes:()=>Object.keys(THEMES).map(id=>({id,name:THEMES[id].ad})),
  openHelp:topic=>{openHelp(topic||'baslangic');return api;},closeHelp:()=>{$('[data-id=help]').hidden=true;return api;},
  getHelpTopics:()=>HELP.map(h=>({id:h.id,title:h.t})),
  diagnose:()=>{const issues=[];let el=host;
    while(el&&el.nodeType===1){const cs=getComputedStyle(el),f=[];
      if(cs.transform&&cs.transform!=='none')f.push('transform');if(cs.filter&&cs.filter!=='none')f.push('filter');if(cs.backdropFilter&&cs.backdropFilter!=='none')f.push('backdrop-filter');
      if(cs.perspective&&cs.perspective!=='none')f.push('perspective');if(cs.contain&&cs.contain!=='none')f.push('contain: '+cs.contain);if(cs.containerType&&cs.containerType!=='normal')f.push('container-type');
      if(cs.willChange&&/transform|filter|perspective/.test(cs.willChange))f.push('will-change: '+cs.willChange);if(cs.zoom&&cs.zoom!=='1'&&cs.zoom!=='normal')f.push('zoom: '+cs.zoom);
      if(/hidden|clip|auto|scroll/.test(cs.overflow))f.push('overflow: '+cs.overflow);
      if(f.length)issues.push((el.tagName.toLowerCase()+(el.id?'#'+el.id:'')+(typeof el.className==='string'&&el.className.trim()?'.'+el.className.trim().split(/\s+/).join('.'):''))+' → '+f.join(', '));
      el=el.parentElement;}
    const r={version:VERSION,quirksMode:document.compatMode!=='CSS1Compat',overlayParent:LAYER.parentElement?LAYER.parentElement.tagName.toLowerCase():null,viewport:innerWidth+'x'+innerHeight,devicePixelRatio:devicePixelRatio,ancestors:issues};
    console.log('PivotStudyo tanı bilgisi:',r);return r;},
  refresh:()=>{render();return api;},destroy,element:ROOT,overlay:LAYER};
{let saved=null;try{saved=OPT.rememberTheme===false?null:localStorage.getItem(KEY+'.tema');}catch(e){}
 applyTheme(OPT.theme&&THEMES[OPT.theme]?OPT.theme:(saved||'acik'),false);}
if(OPT.viewStorage)STORE=OPT.viewStorage;
if(Array.isArray(OPT.conditionalFormats))S.cf=OPT.conditionalFormats.map(normCF);
if(OPT.dashboardStorage)DSTORE=OPT.dashboardStorage;
if(OPT.dashboards){const o=OPT.dashboards;DB.list=clone(Array.isArray(o)?o:(o.list||[]));DB.list.forEach(p=>{p.id=p.id||uid();p.widgets=(p.widgets||[]).map(w=>({id:uid(),D:{},...w}));p.slicers=p.slicers||[];p.sf=p.sf||{};});DB.cur=(o.cur)||(DB.list[0]&&DB.list[0].id);DB.loaded=true;}
applyChrome();
if(Array.isArray(OPT.calculatedFields))S.calc=OPT.calculatedFields.map(normCalc);
if(OPT.layout)setLayout(OPT.layout);
if(OPT.view)S.view=OPT.view;if(OPT.chart)S.chart=OPT.chart;if(OPT.options)S.opts={...S.opts,...OPT.options};
render();
if(OPT.data)loadData(OPT.data,{name:OPT.name});
else if(OPT.url)loadUrl(OPT.url,OPT.request||{}).catch(()=>{});
return api;

}
return{create,version:VERSION,themes:['acik','koyu','lacivert','kum']};
});
