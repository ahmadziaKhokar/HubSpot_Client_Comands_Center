#!/usr/bin/env python3
"""Lightweight local web dashboard for HubSpot workspace.

Stdlib-only HTTP server (no external dependencies, no frameworks).
UI: plain HTML5 + CSS3 + vanilla JS. No CDN assets.
"""
import datetime
import http.server
import json
import os
import re
import shlex
import shutil
import subprocess
import urllib.parse
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import hub  # noqa: E402

PORT = 5050

HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="en" id="htmlRoot">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>HubSpot Workspace — Command Center</title>
<style>
:root{
  --hue:12; --title-fs:18px; --body-fs:14px; --title-color:var(--text);
  --bg:#f4f5f7; --panel:#ffffff; --panel-2:#fafbfc; --line:#e6e8eb;
  --text:#1f2430; --muted:#8b93a1; --sub:#5c6675;
  --brand:hsl(var(--hue),100%,68%); --brand-2:hsl(var(--hue),100%,78%);
  --sel:#eef1f5; --hover:#f0f2f5; --shadow:0 1px 3px rgba(16,24,40,.06),0 1px 2px rgba(16,24,40,.04);
  --c-backlog:#f2711c; --c-next:#2f80ed; --c-progress:#e0a800; --c-review:#8b46c7; --c-blocked:#d64545; --c-done:#2e9e5b;
}
html.dark{
  --bg:#0f1420; --panel:#161d2b; --panel-2:#121826; --line:#263044;
  --text:#e8edf5; --muted:#7d8798; --sub:#a5afbe;
  --sel:#1f293b; --hover:#1d2637; --shadow:0 2px 8px rgba(0,0,0,.25);
  --c-backlog:#ff8a3d; --c-next:#4a9bff; --c-progress:#f0b429; --c-review:#b06ae8; --c-blocked:#ef5b5b; --c-done:#3cc47c;
}
*{box-sizing:border-box;margin:0;padding:0}
html,body{height:100%}
body{background:var(--bg);color:var(--text);font-family:'Roboto',system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;font-size:var(--body-fs);overflow:hidden}
button,input,select,textarea{font-family:inherit;font-size:inherit;color:inherit}
button{cursor:pointer;background:none;border:none}
::-webkit-scrollbar{width:8px;height:8px}
::-webkit-scrollbar-thumb{background:var(--line);border-radius:8px}
::-webkit-scrollbar-track{background:transparent}

/* ---------- App shell ---------- */
@import url('https://fonts.googleapis.com/css2?family=Roboto:wght@400;500;700&display=swap');
.card.moving {
    animation: fly 0.5s ease-in-out;
}
@keyframes fly {
    0% { transform: scale(1); opacity: 1; }
    50% { transform: scale(1.1) rotate(5deg); opacity: 0.5; }
    100% { transform: scale(1) rotate(0deg); opacity: 1; }
}
.app{display:flex;height:100vh;width:100vw}

/* ---------- Sidebar ---------- */
.sidebar{width:244px;min-width:244px;background:var(--panel);border-right:1px solid var(--line);display:flex;flex-direction:column;height:100%;z-index:20;transition:transform .2s}
.brand{display:flex;align-items:center;gap:11px;padding:18px 18px 16px}
.brand-logo{width:38px;height:38px;border-radius:10px;background:linear-gradient(135deg,var(--brand),#ff4d4d);color:#fff;font-weight:800;font-size:14px;display:flex;align-items:center;justify-content:center;letter-spacing:-.5px}
.brand-name{font-weight:700;font-size:14px;line-height:1.2}
.brand-sub{color:var(--muted);font-size:11px;margin-top:2px}
.side-scroll{flex:1;overflow-y:auto;padding:4px 10px 10px}
.side-label{font-size:10px;text-transform:uppercase;letter-spacing:.09em;color:var(--muted);font-weight:700;padding:14px 10px 6px}
.nav-item{display:flex;align-items:center;gap:10px;width:100%;padding:8px 10px;border-radius:8px;color:var(--sub);font-size:13px;font-weight:500;text-align:left;transition:background .12s,color .12s}
.nav-item:hover{background:var(--hover);color:var(--text)}
.nav-item.active{background:var(--sel);color:var(--text);font-weight:600}
.nav-item svg{width:17px;height:17px;flex:none;opacity:.8}
.nav-badge{margin-left:auto;background:var(--brand);color:#fff;font-size:10px;font-weight:700;border-radius:10px;padding:1px 7px}
.nav-chevron{margin-left:auto;width:14px;height:14px;transition:transform .15s}
.nav-chevron.open{transform:rotate(90deg)}
.subnav{padding-left:24px}
.subnav .nav-item{padding:6px 10px;font-size:12.5px}
.subnav .dot{width:7px;height:7px;border-radius:2px;background:var(--muted);flex:none;opacity:.7}
.subnav .nav-item.active .dot{background:var(--brand)}
.create-ws{display:flex;align-items:center;justify-content:center;gap:7px;width:calc(100% - 20px);margin:6px 10px 4px;padding:8px;border:1px dashed var(--line);border-radius:8px;color:var(--sub);font-size:12.5px;font-weight:600}
.create-ws:hover{border-color:var(--brand);color:var(--brand)}
.side-foot{padding:10px;border-top:1px solid var(--line)}
.theme-switch{display:flex;gap:6px;background:var(--bg);border-radius:9px;padding:4px}
.theme-btn{flex:1;display:flex;align-items:center;justify-content:center;gap:6px;padding:7px;border-radius:7px;font-size:12px;font-weight:600;color:var(--muted)}
.theme-btn.active{background:var(--panel);color:var(--text);box-shadow:var(--shadow)}
.theme-btn svg{width:14px;height:14px}

/* ---------- Main ---------- */
.main{flex:1;display:flex;flex-direction:column;min-width:0;height:100%}
.topbar{height:60px;min-height:60px;background:var(--panel);border-bottom:1px solid var(--line);display:flex;align-items:center;gap:20px;padding:0 22px}
.top-title{font-size:16px;font-weight:700;white-space:nowrap}
.top-title .crumb{color:var(--muted);font-weight:500}
.top-menu{color:var(--muted);font-weight:700;letter-spacing:1px;padding:2px 6px}
.views{display:flex;align-items:center;gap:2px;height:100%}
.view-tab{display:flex;align-items:center;gap:6px;padding:0 12px;height:100%;color:var(--muted);font-size:13px;font-weight:600;border-bottom:2px solid transparent;white-space:nowrap}
.view-tab:hover{color:var(--text)}
.view-tab.active{color:var(--brand);border-bottom-color:var(--brand)}
.view-tab svg{width:15px;height:15px}
.top-right{margin-left:auto;display:flex;align-items:center;gap:10px}
.icon-btn{display:flex;align-items:center;justify-content:center;width:32px;height:32px;border-radius:8px;color:var(--sub)}
.icon-btn:hover{background:var(--hover)}
.share-btn{display:flex;align-items:center;gap:7px;border:1px solid var(--line);border-radius:8px;padding:7px 13px;font-size:12.5px;font-weight:600;color:var(--sub)}
.share-btn:hover{border-color:var(--brand);color:var(--brand)}
.share-btn svg{width:14px;height:14px}
.mobile-toggle{display:none}

/* ---------- Toolbar ---------- */
.toolbar{display:flex;align-items:center;gap:8px;padding:14px 22px 10px;flex-wrap:wrap}
.search{position:relative;width:270px;max-width:100%}
.search input{width:100%;background:var(--panel);border:1px solid var(--line);border-radius:8px;padding:8px 12px 8px 34px;font-size:13px;outline:none}
.search input:focus{border-color:var(--brand)}
.search svg{position:absolute;left:10px;top:50%;transform:translateY(-50%);width:15px;height:15px;color:var(--muted)}
.tool-btn{display:flex;align-items:center;gap:6px;border:1px solid var(--line);background:var(--panel);border-radius:8px;padding:7px 11px;font-size:12.5px;font-weight:600;color:var(--sub);white-space:nowrap}
.tool-btn:hover{border-color:var(--brand);color:var(--brand)}
.tool-btn svg{width:14px;height:14px}
.tool-sep{width:1px;height:22px;background:var(--line);margin:0 2px}
.clients-filter{display:flex;gap:5px;flex-wrap:wrap}
.chip{border:1px solid var(--line);background:var(--panel);border-radius:999px;padding:5px 11px;font-size:12px;font-weight:600;color:var(--sub)}
.chip:hover{border-color:var(--brand)}
.chip.active{background:var(--brand);border-color:var(--brand);color:#fff}
.add-task{margin-left:auto;display:flex;align-items:center;gap:6px;background:var(--brand);color:#fff;border-radius:8px;padding:8px 14px;font-size:12.5px;font-weight:700;box-shadow:var(--shadow)}
.add-task:hover{background:var(--brand-2)}
.add-task svg{width:15px;height:15px}
.action-btn{display:flex;align-items:center;gap:6px;border:1px solid var(--line);background:var(--panel);border-radius:8px;padding:7px 11px;font-size:12.5px;font-weight:600;color:var(--sub)}
.action-btn:hover{border-color:var(--brand);color:var(--brand)}
.action-btn svg{width:14px;height:14px}

/* ---------- Board ---------- */
.board-wrap{flex:1;overflow:auto;padding:4px 22px 22px}
.board{display:flex;gap:14px;align-items:flex-start;min-width:min-content}
.column{width:268px;min-width:268px;background:var(--panel-2);border:1px solid var(--line);border-radius:11px;overflow:hidden}
.col-head{display:flex;align-items:center;gap:8px;padding:11px 13px;color:#fff;font-size:12.5px;font-weight:700}
.col-head .c-dot{width:8px;height:8px;border-radius:50%;background:rgba(255,255,255,.85)}
.col-count{margin-left:auto;background:rgba(255,255,255,.25);border-radius:999px;padding:1px 8px;font-size:11px}
.col-add{width:22px;height:22px;border-radius:6px;background:rgba(255,255,255,.22);display:flex;align-items:center;justify-content:center;font-size:17px;line-height:1;font-weight:400}
.col-add:hover{background:rgba(255,255,255,.38)}
.col-body{padding:10px;display:flex;flex-direction:column;gap:9px;min-height:60px}
.card{background:var(--panel);border:1px solid var(--line);border-radius:9px;padding:11px 12px;box-shadow:var(--shadow);cursor:pointer;position:relative;transition:border-color .12s,transform .12s}
.card:hover{border-color:var(--brand);transform:translateY(-1px)}
.card-del{position:absolute;top:6px;right:6px;width:20px;height:20px;border-radius:6px;background:var(--sel);color:var(--muted);font-size:15px;line-height:1;display:flex;align-items:center;justify-content:center;opacity:.5;transition:opacity .12s,background .12s,color .12s}
.card:hover .card-del,.card-del:focus{opacity:1}
.card-del:hover{background:rgba(214,69,69,.18);color:var(--c-blocked)}
.card.removing{animation:cardOut .22s ease forwards}
@keyframes cardOut{to{transform:scale(.85) translateX(24px);opacity:0}}
.card{cursor:grab}
.card.dragging{opacity:.45;transform:rotate(1.5deg);box-shadow:0 14px 34px rgba(0,0,0,.3)}
.col-body.drag-over{outline:2px dashed var(--brand);outline-offset:-3px;background:rgba(124,108,247,.06);border-radius:9px}
.card.drop-before{box-shadow:0 -3px 0 var(--brand),0 1px 3px var(--shadow)}
.card.drop-after{box-shadow:0 3px 0 var(--brand),0 1px 3px var(--shadow)}
/* Visible keyboard focus for every interactive element (WCAG 2.1 AA) */
:where(button,a,input,select,textarea,[tabindex]):focus-visible{outline:2px solid var(--brand);outline-offset:2px;border-radius:6px}
.skip-link{position:absolute;left:-9999px;top:8px;z-index:999;background:var(--panel);color:var(--brand);padding:8px 12px;border:1px solid var(--brand);border-radius:8px}
.skip-link:focus{left:8px}
.card-main{cursor:pointer;border-radius:6px}
.card-main:hover .card-title{color:var(--brand)}
.card-crumb{font-size:10.5px;color:var(--muted);font-weight:600;display:flex;align-items:center;gap:4px;margin-bottom:6px;padding-right:22px}
.card-tools{margin-left:auto;display:inline-flex;gap:2px}
.card-move-btn{width:22px;height:22px;line-height:1;border-radius:5px;background:var(--sel);color:var(--sub);border:1px solid var(--line);font-size:12px;font-weight:700;display:inline-flex;align-items:center;justify-content:center}
.card-move-btn:hover{background:var(--brand);color:#fff;border-color:var(--brand)}
.card-crumb .sep{opacity:.6}
.col-scope{font-size:10px;font-weight:600;padding:1px 6px;border-radius:999px;background:rgba(255,255,255,.2);color:inherit;margin-left:4px;white-space:nowrap}
.card-title{font-size:13px;font-weight:600;line-height:1.35;color:var(--text)}
.card-desc{font-size:11.5px;color:var(--muted);line-height:1.4;margin-top:5px;display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden}
.card-foot{display:flex;align-items:center;gap:6px;margin-top:10px;flex-wrap:wrap}
.tag{font-size:10px;font-weight:700;padding:2px 7px;border-radius:5px}
.tag-client{background:var(--sel);color:var(--sub)}
.tag-pri{font-size:10px;font-weight:700;padding:2px 7px;border-radius:5px}
.pri-high{background:rgba(214,69,69,.14);color:var(--c-blocked)}
.pri-urgent{background:rgba(214,69,69,.22);color:var(--c-blocked)}
.pri-normal{background:rgba(47,128,237,.14);color:var(--c-next)}
.pri-low{background:var(--sel);color:var(--muted)}
.card-meta{margin-left:auto;display:flex;align-items:center;gap:7px;color:var(--muted);font-size:11px}
.card-meta svg{width:13px;height:13px}
.avatar{width:20px;height:20px;border-radius:50%;background:linear-gradient(135deg,var(--brand),#8b46c7);color:#fff;font-size:9px;font-weight:700;display:flex;align-items:center;justify-content:center}
.card-move{margin-top:9px;width:100%;background:var(--panel-2);border:1px solid var(--line);border-radius:6px;padding:5px 7px;font-size:11px;color:var(--sub);outline:none}
.card-move:focus{border-color:var(--brand)}
.add-card{width:100%;border:1px dashed var(--line);border-radius:8px;padding:8px;color:var(--muted);font-size:12px;font-weight:600;text-align:center}
.add-card:hover{border-color:var(--brand);color:var(--brand)}
.empty-col{color:var(--muted);font-size:11.5px;text-align:center;padding:10px 4px}

/* ---------- List view ---------- */
.list-wrap{flex:1;overflow:auto;padding:4px 22px 22px}
table{width:100%;border-collapse:collapse;background:var(--panel);border:1px solid var(--line);border-radius:10px;overflow:hidden}
th,td{text-align:left;padding:11px 14px;font-size:12.5px;border-bottom:1px solid var(--line)}
th{font-size:10.5px;text-transform:uppercase;letter-spacing:.06em;color:var(--muted);font-weight:700;background:var(--panel-2)}
tbody tr:hover{background:var(--hover)}
tbody tr{cursor:pointer}
.pill{font-size:10.5px;font-weight:700;padding:2px 8px;border-radius:999px;color:#fff}

/* ---------- Calendar / Gantt / Table views ---------- */
.data-view-wrap{flex:1;overflow:auto;padding:6px 22px 24px}
.dv-head{display:flex;align-items:center;gap:10px;flex-wrap:wrap;margin:4px 0 12px}
.dv-title{font-size:16px;font-weight:700;margin-right:auto}
.dv-sub{font-size:12px;color:var(--muted)}
.dv-btn{border:1px solid var(--line);background:var(--panel);color:var(--sub);border-radius:7px;padding:5px 10px;font-size:12px;font-weight:600}
.dv-btn:hover{border-color:var(--brand);color:var(--brand)}
.dv-btn.active{background:var(--brand);border-color:var(--brand);color:#fff}
.cal-grid{display:grid;grid-template-columns:repeat(7,minmax(110px,1fr));background:var(--panel);border:1px solid var(--line);border-radius:10px;overflow:hidden}
.cal-dow{background:var(--panel-2);padding:8px 10px;font-size:10.5px;font-weight:700;text-transform:uppercase;letter-spacing:.06em;color:var(--muted);border-bottom:1px solid var(--line)}
.cal-cell{min-height:112px;border-right:1px solid var(--line);border-bottom:1px solid var(--line);padding:6px 7px;display:flex;flex-direction:column;gap:4px}
.cal-cell:nth-child(7n){border-right:none}
.cal-cell.out{background:var(--panel-2);opacity:.55}
.cal-day{font-size:11px;font-weight:700;color:var(--sub);display:flex;align-items:center;justify-content:space-between}
.cal-day.today span{background:var(--brand);color:#fff;border-radius:999px;padding:1px 6px}
.cal-add{font-size:13px;color:var(--muted);line-height:1;padding:0 3px;border-radius:4px}
.cal-add:hover{color:var(--brand);background:var(--sel)}
.cal-chip{font-size:11px;line-height:1.3;padding:3px 6px;border-radius:5px;background:var(--sel);border-left:3px solid var(--brand);color:var(--text);cursor:pointer;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;text-align:left}
.cal-chip:hover{background:var(--hover)}
.dv-section{font-size:11px;font-weight:700;text-transform:uppercase;letter-spacing:.06em;color:var(--muted);margin:16px 0 8px}
.dv-unsched{display:flex;flex-wrap:wrap;gap:6px}
.dv-empty{padding:26px;text-align:center;color:var(--muted);font-size:13px}
.gantt-scroll{overflow:auto;border:1px solid var(--line);border-radius:10px;background:var(--panel)}
.gantt-head{display:flex;min-width:max-content;background:var(--panel-2);border-bottom:1px solid var(--line);position:sticky;top:0;z-index:2}
.gantt-label-col{width:280px;min-width:280px;padding:9px 12px;font-size:10.5px;font-weight:700;text-transform:uppercase;letter-spacing:.06em;color:var(--muted);border-right:1px solid var(--line);position:sticky;left:0;background:var(--panel-2);z-index:3}
.gantt-months{display:flex}
.gantt-month{padding:6px 10px;font-size:11px;font-weight:700;color:var(--sub);border-right:1px solid var(--line)}
.gantt-days{display:flex}
.gantt-day{width:28px;min-width:28px;text-align:center;padding:5px 0;font-size:10px;color:var(--muted);border-right:1px solid var(--line)}
.gantt-day.weekend{background:var(--panel-2)}
.gantt-day.today{background:var(--sel);color:var(--brand);font-weight:700}
.gantt-row{display:flex;min-width:max-content;border-bottom:1px solid var(--line)}
.gantt-row:last-child{border-bottom:none}
.gantt-row:hover{background:var(--hover)}
.gantt-task{width:280px;min-width:280px;padding:8px 12px;border-right:1px solid var(--line);position:sticky;left:0;background:var(--panel);z-index:1;cursor:pointer;overflow:hidden}
.gantt-row:hover .gantt-task{background:var(--hover)}
.gantt-task b{display:block;font-size:12px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.gantt-task small{font-size:10.5px;color:var(--muted)}
.gantt-track{position:relative;display:flex}
.gantt-cell{width:28px;min-width:28px;border-right:1px solid var(--line)}
.gantt-cell.weekend{background:var(--panel-2)}
.gantt-bar{position:absolute;top:7px;height:24px;border-radius:6px;color:#fff;font-size:10.5px;font-weight:600;display:flex;align-items:center;padding:0 8px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;cursor:pointer;box-shadow:var(--shadow)}
.gantt-bar:hover{filter:brightness(1.08)}
th.sortable{cursor:pointer;user-select:none}
th.sortable:hover{color:var(--brand)}
th.sortable .arrow{opacity:.45;margin-left:4px}
th.sortable.sorted .arrow{opacity:1;color:var(--brand)}
td.title-cell b{display:block;max-width:440px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
td.title-cell small{color:var(--muted);font-size:11px}

/* ---------- Checklist panel ---------- */
.check-panel{padding:8px 22px 0}
.check-card{background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:13px 15px;display:flex;align-items:center;gap:12px;flex-wrap:wrap}
.check-card .label{font-size:12.5px;font-weight:700;color:var(--sub)}
.check-list{display:flex;gap:8px;flex-wrap:wrap;flex:1}
.check-item{display:flex;align-items:center;gap:6px;border:1px solid var(--line);border-radius:7px;padding:5px 9px;font-size:11.5px;color:var(--sub);cursor:pointer}
.check-item.done{background:rgba(46,158,91,.12);border-color:rgba(46,158,91,.4);color:var(--c-done)}
.check-item input{accent-color:var(--brand)}
.check-count{font-size:11px;color:var(--muted);font-weight:600}

/* ---------- Modal ---------- */
.nc-modal{max-width:620px;max-height:88vh;overflow-y:auto}
.nc-hint{font-size:12px;color:var(--muted);margin:-6px 0 12px}
.nc-hint code,.nc-item code{font-family:monospace;background:var(--sel);padding:1px 4px;border-radius:4px}
.nc-section-head{font-size:11px;font-weight:700;letter-spacing:.06em;text-transform:uppercase;color:var(--sub);margin:14px 0 7px;border-top:1px solid var(--line);padding-top:10px}
.nc-sub{font-weight:400;text-transform:none;letter-spacing:0;color:var(--muted)}
.nc-list{display:flex;flex-direction:column;gap:5px}
.nc-item{display:flex;align-items:center;gap:9px;font-size:13px;color:var(--text);padding:6px 9px;border:1px solid var(--line);border-radius:7px;background:var(--sel)}
.nc-item input[type=checkbox]{accent-color:var(--brand);width:15px;height:15px;flex:none}
.nc-item span{flex:1;min-width:0;overflow-wrap:anywhere}
.nc-edit-btn{border:1px solid var(--line);background:var(--panel);color:var(--sub);border-radius:5px;padding:3px 8px;font-size:11px;font-weight:600;flex:none}
.nc-edit-btn:hover{border-color:var(--brand);color:var(--brand)}
.nc-editor{margin:0 0 4px}
.nc-editor textarea{width:100%;box-sizing:border-box;background:var(--panel);color:var(--text);border:1px solid var(--line);border-radius:7px;padding:8px 10px;font-family:monospace;font-size:11.5px;resize:vertical}
.nc-error{margin-top:10px;padding:8px 10px;border-radius:7px;background:rgba(214,69,69,.16);border:1px solid var(--c-blocked);color:var(--c-blocked);font-size:12.5px}
.overlay{position:fixed;inset:0;background:rgba(8,12,20,.5);display:none;align-items:center;justify-content:center;z-index:60;padding:20px}
.overlay.show{display:flex}
.modal{background:var(--panel);border:1px solid var(--line);border-radius:14px;width:min(520px,100%);max-height:88vh;overflow:auto;box-shadow:0 20px 60px rgba(0,0,0,.3);padding:22px}
.modal-head{display:flex;align-items:flex-start;justify-content:space-between;gap:12px}
.modal-id{font-family:ui-monospace,monospace;font-size:11px;color:var(--brand);font-weight:700}
.modal-title{font-size:18px;font-weight:700;margin-top:5px;line-height:1.3}
.close-btn{font-size:22px;color:var(--muted);line-height:1;padding:2px 6px;border-radius:6px}
.close-btn:hover{background:var(--hover);color:var(--text)}
.modal-grid{display:grid;grid-template-columns:110px 1fr;gap:10px 12px;margin-top:18px;font-size:13px}
.modal-grid .k{color:var(--muted);font-weight:600}
.modal-grid .v{color:var(--text)}
.field-label{display:block;font-size:11px;font-weight:700;color:var(--muted);text-transform:uppercase;letter-spacing:.05em;margin:16px 0 6px}
.modal textarea,.modal select,.modal input[type=text]{width:100%;background:var(--panel-2);border:1px solid var(--line);border-radius:8px;padding:9px 11px;font-size:13px;outline:none;resize:vertical}
.modal textarea:focus,.modal select:focus,.modal input:focus{border-color:var(--brand)}
.modal-actions{display:flex;gap:8px;justify-content:flex-end;margin-top:20px}
.btn-save{background:var(--brand);color:#fff;border-radius:8px;padding:8px 16px;font-size:12.5px;font-weight:700}
.btn-save:hover{background:var(--brand-2)}
.btn-cancel{border:1px solid var(--line);border-radius:8px;padding:8px 16px;font-size:12.5px;font-weight:600;color:var(--sub)}
.notes-box{white-space:pre-wrap;color:var(--sub);font-size:12.5px;line-height:1.5;background:var(--panel-2);border:1px solid var(--line);border-radius:8px;padding:10px}

/* ---------- Global web dialogs (no native browser popups) ---------- */
.del-modal{max-width:440px}
.del-message{font-size:14px;line-height:1.55;color:var(--text);margin-top:16px;overflow-wrap:anywhere}
.del-hint{font-size:12px;color:var(--muted);margin-top:10px}
.btn-del-hold{position:relative;overflow:hidden;isolation:isolate;background:#8e2b22;color:#fff;border:0;border-radius:8px;padding:9px 20px;font-size:12.5px;font-weight:700;min-width:122px;cursor:pointer;user-select:none;-webkit-user-select:none;touch-action:none;box-shadow:0 2px 8px rgba(142,43,34,.25)}
.btn-del-hold:hover{background:#a13227}
.btn-del-hold:focus-visible{outline:2px solid var(--brand);outline-offset:2px}
.btn-del-hold .del-fill{position:absolute;left:0;top:0;bottom:0;width:0;background:#e74c3c;transition:width .25s ease;pointer-events:none;z-index:-1}
.btn-del-hold.holding .del-fill{width:100%;transition:width 3s linear}
.btn-del-hold .del-label{position:relative;z-index:1;pointer-events:none}
.btn-del-hold.holding{cursor:grabbing}
.dlg-input{width:100%;background:var(--panel-2);border:1px solid var(--line);border-radius:8px;padding:9px 11px;font-size:13px;color:var(--text);outline:none;margin-top:14px;box-sizing:border-box}
.dlg-input:focus{border-color:var(--brand)}

/* ---------- Add-task modal ---------- */
.form-row{margin-top:13px}
.form-row label{display:block;font-size:11px;font-weight:700;color:var(--muted);text-transform:uppercase;letter-spacing:.05em;margin-bottom:5px}
.form-row input,.form-row select{width:100%;background:var(--panel-2);border:1px solid var(--line);border-radius:8px;padding:9px 11px;font-size:13px;outline:none}
.form-row input:focus,.form-row select:focus{border-color:var(--brand)}
.form-two{display:grid;grid-template-columns:1fr 1fr;gap:10px}

/* ---------- Toast ---------- */
.toast{position:fixed;bottom:22px;right:22px;background:var(--text);color:var(--panel);border-radius:9px;padding:11px 16px;font-size:13px;font-weight:600;box-shadow:0 8px 24px rgba(0,0,0,.25);transform:translateY(80px);opacity:0;transition:.25s;z-index:80}
.toast.show{transform:translateY(0);opacity:1}

/* ---------- Other views ---------- */
.placeholder{flex:1;display:flex;align-items:center;justify-content:center;flex-direction:column;gap:10px;color:var(--muted)}
.placeholder svg{width:42px;height:42px;opacity:.5}
.placeholder h3{color:var(--sub);font-size:15px}

/* ---------- Custom styling controls ---------- */
.customize-btn{display:flex;align-items:center;justify-content:center;gap:8px;width:100%;padding:9px;border:1px solid var(--line);border-radius:9px;background:var(--panel-2);color:var(--sub);font-size:12.5px;font-weight:700;margin-bottom:10px}
.customize-btn:hover{border-color:var(--brand);color:var(--brand)}
.customize-btn svg{width:15px;height:15px}
.hue-row{display:flex;align-items:center;gap:12px}
input[type=range]{width:100%;accent-color:var(--brand)}
.hue-preview{width:30px;height:30px;border-radius:8px;flex:none;border:1px solid var(--line);background:hsl(var(--hue),100%,68%)}
.hue-presets{display:flex;gap:8px;margin-top:10px}
.hue-presets button{width:22px;height:22px;border-radius:50%;background:hsl(var(--p),100%,65%);box-shadow:0 0 0 1px var(--line);transition:transform .12s}
.hue-presets button:hover{transform:scale(1.15)}
.field-label span.rval{float:right;color:var(--brand);font-family:ui-monospace,monospace}
.client-note{float:right;color:var(--brand);font-size:10.5px;font-weight:700}
.col-name{white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:140px}
.col-edit{width:19px;height:19px;border-radius:5px;background:rgba(255,255,255,.18);display:flex;align-items:center;justify-content:center;font-size:11px;line-height:1;color:#fff}
.col-edit:hover{background:rgba(255,255,255,.35)}
.col-color-pick{position:relative;width:20px;height:20px;border-radius:5px;background:rgba(255,255,255,.22);display:flex;align-items:center;justify-content:center;color:#fff;flex:none;cursor:pointer}
.col-color-pick:hover{background:rgba(255,255,255,.4)}
.col-color-pick svg{width:12px;height:12px}
.col-color-pick input{position:absolute;inset:0;width:100%;height:100%;opacity:0;cursor:pointer;border:none;padding:0}
.col-edit-row{display:grid;grid-template-columns:1fr 96px;gap:10px;align-items:end}
.modal input[type=color]{width:100%;height:37px;padding:2px;border:1px solid var(--line);border-radius:8px;background:var(--panel-2);cursor:pointer}
.modal input[type=color]::-webkit-color-swatch-wrapper{padding:2px}
.modal input[type=color]::-webkit-color-swatch{border:none;border-radius:5px}
.color-row{display:flex;align-items:center;gap:10px}
.color-row input[type=color]{width:58px;height:34px;padding:2px;flex:none;border:1px solid var(--line);border-radius:8px;background:var(--panel-2);cursor:pointer}
.color-row .tool-btn{padding:6px 10px;font-size:11.5px}
.col-rename-input{background:rgba(255,255,255,.22);border:1px solid rgba(255,255,255,.55);border-radius:5px;color:#fff;font-size:inherit;font-weight:700;padding:2px 6px;width:130px;outline:none}
.style-sample{margin-top:16px;border:1px dashed var(--line);border-radius:8px;padding:12px;background:var(--panel-2)}
.sample-title{font-size:var(--title-fs);font-weight:700;color:var(--text);line-height:1.25}
.sample-body{font-size:var(--body-fs);color:var(--sub);margin-top:6px}
.style-note{font-size:11px;color:var(--muted);margin-top:6px}

/* ---------- Dynamic typography (persisted in localStorage) ---------- */
.top-title,.modal-title{font-size:var(--title-fs)}
.brand-name{font-size:calc(var(--title-fs) - 4px)}
.brand-logo{background:linear-gradient(135deg,var(--brand),hsl(calc(var(--hue) + 25),100%,60%))}
.avatar{background:linear-gradient(135deg,var(--brand),hsl(calc(var(--hue) + 110),70%,55%))}
.nav-item,.view-tab,.tool-btn,.chip,.share-btn,.action-btn,.add-task,.btn-save,.btn-cancel,.check-card .label,.check-item,.form-row input,.form-row select,.modal textarea,.modal select,.modal input[type=text],.notes-box,.col-head,.empty-col,.add-card{font-size:calc(var(--body-fs) - .5px)}
.card-title{font-size:calc(var(--body-fs) - 1px)}
.card-desc,.card-crumb,.card-meta,.tag,.tag-pri,.side-label,.field-label,.form-row label,.check-count,.placeholder p{font-size:calc(var(--body-fs) - 2px)}
th,td{font-size:calc(var(--body-fs) - 1.5px)}
/* User-selected title color (falls back to theme text color) */
.top-title,.modal-title,.brand-name,.card-title,.sample-title{color:var(--title-color)}

@media(max-width:900px){
  .sidebar{position:fixed;left:0;top:0;bottom:0;transform:translateX(-100%)}
  .sidebar.open{transform:translateX(0)}
  .mobile-toggle{display:flex}
  .views{display:none}
  .top-title .crumb{display:none}
}
</style>
</head>
<body>
<a class="skip-link" href="#boardWrap">Skip to board</a>
<div class="app" id="mainContent">

  <!-- ============ SIDEBAR ============ -->
  <aside class="sidebar" id="sidebar">
    <div class="brand">
      <div class="brand-logo">HS</div>
      <div>
        <div class="brand-name">HubSpot Workspace</div>
        <div class="brand-sub">Command Center</div>
      </div>
    </div>
    <div class="side-scroll">
      <div class="side-label">Menu</div>
      <button class="nav-item active" data-view="board"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="3" width="7" height="7"/><rect x="14" y="3" width="7" height="7"/><rect x="3" y="14" width="7" height="7"/><rect x="14" y="14" width="7" height="7"/></svg>Dashboard</button>
      <button class="nav-item" data-view="activity"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M13 2L3 14h9l-1 8 10-12h-9z"/></svg>Activity<span class="nav-badge" id="activity-badge">2</span></button>
      <button class="nav-item" data-view="updates"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"/><path d="M12 6v6l4 2"/></svg>All Updates</button>

      <div class="side-label">Workspace</div>
      <button class="create-ws" onclick="openAddTask()"><svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2"><path d="M12 5v14M5 12h14"/></svg>Quick Add Task</button>
      <button class="create-ws" onclick="openNewClientWizard()"><svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2"><path d="M12 5v14M5 12h14"/></svg>New Client</button>
      <button class="nav-item" data-view="daily"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M9 11l3 3L22 4"/><path d="M21 12v7a2 2 0 01-2 2H5a2 2 0 01-2-2V5a2 2 0 012-2h11"/></svg>Daily Checklist</button>
      <button class="nav-item" id="clientsToggle"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M3 7h6l2 3h10v10a2 2 0 01-2 2H3a2 2 0 01-2-2V9a2 2 0 012-2z"/></svg>Client Projects<svg class="nav-chevron open" id="clientsChevron" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M9 18l6-6-6-6"/></svg></button>
      <div class="subnav" id="clientsSubnav"><!-- dynamic --></div>
      <button class="nav-item" data-view="support"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"/><path d="M9.1 9a3 3 0 015.8 1c0 2-3 3-3 3M12 17h.01"/></svg>Customer Support</button>

      <div class="side-label">Admin</div>
      <button class="nav-item" onclick="runAction('daily')"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8z"/><path d="M14 2v6h6M9 15h6M9 11h4"/></svg>Generate Daily Log</button>
      <button class="nav-item" onclick="runAction('sync')"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 2v6h-6M3 12a9 9 0 0115.5-6.4L21 8M3 22v-6h6M21 12a9 9 0 01-15.5 6.4L3 16"/></svg>Sync Tracker</button>
      <button class="nav-item" data-view="settings"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="3"/><path d="M19.4 15a1.7 1.7 0 00.3 1.9l.1.1a2 2 0 11-2.8 2.8l-.1-.1a1.7 1.7 0 00-1.9-.3 1.7 1.7 0 00-1 1.5V21a2 2 0 11-4 0v-.1a1.7 1.7 0 00-1.1-1.5 1.7 1.7 0 00-1.9.3l-.1.1a2 2 0 11-2.8-2.8l.1-.1a1.7 1.7 0 00.3-1.9 1.7 1.7 0 00-1.5-1H3a2 2 0 110-4h.1a1.7 1.7 0 001.5-1.1 1.7 1.7 0 00-.3-1.9l-.1-.1a2 2 0 112.8-2.8l.1.1a1.7 1.7 0 001.9.3H9a1.7 1.7 0 001-1.5V3a2 2 0 114 0v.1a1.7 1.7 0 001 1.5 1.7 1.7 0 001.9-.3l.1-.1a2 2 0 112.8 2.8l-.1.1a1.7 1.7 0 00-.3 1.9V9a1.7 1.7 0 001.5 1H21a2 2 0 110 4h-.1a1.7 1.7 0 00-1.5 1z"/></svg>Settings</button>
    </div>
    <div class="side-foot">
      <button class="customize-btn" onclick="openStyleModal()"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M4 21v-7M4 10V3M12 21v-9M12 8V3M20 21v-5M20 12V3M1 14h6M9 8h6M17 16h6"/></svg>Custom Styling</button>
      <div class="theme-switch">
        <button class="theme-btn active" id="btnLight" onclick="setTheme('light')"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="5"/><path d="M12 1v2M12 21v2M4.2 4.2l1.4 1.4M18.4 18.4l1.4 1.4M1 12h2M21 12h2M4.2 19.8l1.4-1.4M18.4 5.6l1.4-1.4"/></svg>Light</button>
        <button class="theme-btn" id="btnDark" onclick="setTheme('dark')"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 12.8A9 9 0 1111.2 3a7 7 0 009.8 9.8z"/></svg>Dark</button>
      </div>
    </div>
  </aside>

  <!-- ============ MAIN ============ -->
  <div class="main">
    <header class="topbar">
      <button class="icon-btn mobile-toggle" onclick="document.getElementById('sidebar').classList.toggle('open')"><svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2"><path d="M3 12h18M3 6h18M3 18h18"/></svg></button>
      <div class="top-title"><span class="crumb">Client Projects / </span><span id="viewTitle">Workspace Board</span></div>
      <button class="top-menu">···</button>
      <nav class="views">
        <button class="view-tab" data-view="list"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M8 6h13M8 12h13M8 18h13M3 6h.01M3 12h.01M3 18h.01"/></svg>List</button>
        <button class="view-tab active" data-view="board"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="3" width="7" height="9"/><rect x="14" y="3" width="7" height="5"/><rect x="14" y="12" width="7" height="9"/><rect x="3" y="16" width="7" height="5"/></svg>Board</button>
        <button class="view-tab" data-view="calendar"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="4" width="18" height="18" rx="2"/><path d="M16 2v4M8 2v4M3 10h18"/></svg>Calendar</button>
        <button class="view-tab" data-view="gantt"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M4 6h10M4 12h16M4 18h7"/></svg>Gantt</button>
        <button class="view-tab" data-view="table"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18M3 15h18M9 3v18"/></svg>Table</button>
      </nav>
      <div class="top-right">
        <span id="current-date" class="check-count"></span>
        <button class="share-btn" onclick="runAction('sync')"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="18" cy="5" r="3"/><circle cx="6" cy="12" r="3"/><circle cx="18" cy="19" r="3"/><path d="M8.6 13.5l6.8 4M15.4 6.5l-6.8 4"/></svg>Sync</button>
        <button class="icon-btn" onclick="openStyleModal()" title="Custom Styling"><svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2"><path d="M4 21v-7M4 10V3M12 21v-9M12 8V3M20 21v-5M20 12V3M1 14h6M9 8h6M17 16h6"/></svg></button>
        <button class="icon-btn" onclick="refreshData()" title="Refresh"><svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 2v6h-6M3 12a9 9 0 0115.5-6.4L21 8M3 22v-6h6M21 12a9 9 0 01-15.5 6.4L3 16"/></svg></button>
      </div>
    </header>

    <div class="toolbar">
      <div class="search"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="8"/><path d="M21 21l-4.3-4.3"/></svg><input id="searchInput" placeholder="Search tasks..." oninput="renderAll()"></div>
      <button class="tool-btn" title="Filter by client"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M4 5h16l-6 7v6l-4 2v-8z"/></svg>Filter</button>
      <select id="sortSelect" class="tool-btn select-dropdown" onchange="changeSort(this.value)" aria-label="Sort tasks">
        <option value="default">Sort: Default</option>
        <option value="priority">Sort: Priority</option>
        <option value="title">Sort: Title A-Z</option>
        <option value="due">Sort: Due Date</option>
        <option value="newest">Sort: Newest</option>
      </select>
      <button class="tool-btn" onclick="renderAll()" title="Grouped by status"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="3" y="3" width="7" height="7"/><rect x="14" y="3" width="7" height="7"/><rect x="3" y="14" width="7" height="7"/><rect x="14" y="14" width="7" height="7"/></svg>Group by status</button>
      <button class="tool-btn" onclick="openRenameModal()" title="Rename board columns and change their colors"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M12 20h9M16.5 3.5a2.1 2.1 0 013 3L7 19l-4 1 1-4z"/></svg>Rename / Colors</button>
      <button class="tool-btn" onclick="openAddColumnModal()" title="Add a custom column for a client"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M12 5v14M5 12h14"/></svg>Add Column</button>
      <div class="tool-sep"></div>
      <div class="clients-filter" id="clientChips"></div>
      <button class="add-task" onclick="openAddTask()"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M12 5v14M5 12h14"/></svg>Add Task</button>
    </div>

    <div class="check-panel" id="checkPanel"><div class="check-card"><span class="label">Daily Routine</span><div class="check-list" id="checkList"></div><span class="check-count" id="checkCount"></span></div></div>

    <div class="board-wrap" id="boardWrap" tabindex="-1"><div class="board" id="board"></div></div>
    <div class="list-wrap" id="listWrap" style="display:none"></div>
    <div class="data-view-wrap" id="calWrap" style="display:none"></div>
    <div class="data-view-wrap" id="ganttWrap" style="display:none"></div>
    <div class="data-view-wrap" id="tableWrap" style="display:none"></div>
    <div class="placeholder" id="placeholder" style="display:none"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="3" y="3" width="18" height="18" rx="2"/><path d="M3 9h18M9 21V9"/></svg><h3 id="placeholderTitle">View</h3><p>This view is not available yet.</p></div>
  </div>
</div>

<!-- ============ MODALS ============ -->
<div class="overlay" id="detailOverlay" onclick="if(event.target===this)closeModal('detailOverlay')">
  <div class="modal">
    <div class="modal-head"><div><div class="modal-id" id="dId"></div><div class="modal-title" id="dTitle"></div></div><button class="close-btn" onclick="closeModal('detailOverlay')">×</button></div>
    <div class="modal-grid">
      <div class="k">Client</div><div class="v" id="dClient"></div>
      <div class="k">Status</div><div class="v" id="dStatus"></div>
      <div class="k">Priority</div><div class="v" id="dPriority"></div>
      <div class="k">Due</div><div class="v" id="dDue"></div>
      <div class="k">Created</div><div class="v" id="dCreated"></div>
      <div class="k">Blocker</div><div class="v" id="dBlocker"></div>
    </div>
    <label class="field-label">Notes</label><div class="notes-box" id="dNotes"></div>
    <label class="field-label">Edit Notes</label><textarea id="dNotesEdit" rows="3" placeholder="Add context, acceptance criteria, links..."></textarea>
    <label class="field-label">Move / Update</label>
    <select id="dStatusSel"><option value="queue">Backlog</option><option value="next">Next</option><option value="progress">In Progress</option><option value="review">Revision</option><option value="blocked">Blocked</option><option value="done">Done</option></select>
    <label class="field-label">Due date</label><input type="date" id="dDueEdit">
    <label class="field-label">Blocker reason (leave blank to clear)</label><input type="text" id="dBlockerEdit" placeholder="e.g. Waiting on client approval">
    <div class="modal-actions"><button class="btn-cancel" onclick="closeModal('detailOverlay')">Cancel</button><button class="btn-save" onclick="saveDetail()">Save Changes</button></div>
  </div>
</div>

<div class="overlay" id="addOverlay" onclick="if(event.target===this)closeModal('addOverlay')">
  <div class="modal">
    <div class="modal-head"><div><div class="modal-id">NEW TASK</div><div class="modal-title">Add a task</div></div><button class="close-btn" onclick="closeModal('addOverlay')">×</button></div>
    <div class="form-row"><label>Title</label><input type="text" id="aTitle" placeholder="What needs to be done?" autofocus></div>
    <div class="form-two">
      <div class="form-row"><label>Client <span class="client-note" id="aClientNote"></span></label><select id="aClient"></select></div>
      <div class="form-row"><label>Priority</label><select id="aPriority"><option value="normal">Normal</option><option value="high">High</option><option value="urgent">Urgent</option><option value="low">Low</option></select></div>
    </div>
    <div class="form-two">
      <div class="form-row"><label>Status</label><select id="aStatus"><option value="queue">Backlog</option><option value="next">Next</option><option value="progress">In Progress</option><option value="review">Revision</option><option value="blocked">Blocked</option><option value="done">Done</option></select></div>
      <div class="form-row"><label>Due date</label><input type="text" id="aDue" placeholder="YYYY-MM-DD"></div>
    </div>
    <div class="modal-actions"><button class="btn-cancel" onclick="closeModal('addOverlay')">Cancel</button><button class="btn-save" onclick="submitAdd()">Add Task</button></div>
  </div>
</div>

<div class="overlay" id="renameOverlay" onclick="if(event.target===this)closeModal('renameOverlay')">
  <div class="modal">
    <div class="modal-head"><div><div class="modal-id">BOARD</div><div class="modal-title">Rename &amp; color columns</div></div><button class="close-btn" onclick="closeModal('renameOverlay')">×</button></div>
    <div class="col-edit-row"><div class="form-row"><label>Backlog column</label><input type="text" id="rn-backlog"></div><div class="form-row"><label>Color</label><input type="color" id="rc-backlog"></div></div>
    <div class="col-edit-row"><div class="form-row"><label>In Progress column</label><input type="text" id="rn-progress"></div><div class="form-row"><label>Color</label><input type="color" id="rc-progress"></div></div>
    <div class="col-edit-row"><div class="form-row"><label>Revision column</label><input type="text" id="rn-review"></div><div class="form-row"><label>Color</label><input type="color" id="rc-review"></div></div>
    <div class="col-edit-row"><div class="form-row"><label>Blocked column</label><input type="text" id="rn-blocked"></div><div class="form-row"><label>Color</label><input type="color" id="rc-blocked"></div></div>
    <div class="col-edit-row"><div class="form-row"><label>Done column</label><input type="text" id="rn-done"></div><div class="form-row"><label>Color</label><input type="color" id="rc-done"></div></div>
    <div class="style-note">Names and colors are saved in this browser and survive reloads. Task statuses stay unchanged.</div>
    <div class="modal-actions"><button class="btn-cancel" onclick="resetColNames()">Reset defaults</button><button class="btn-save" onclick="saveAllColNames()">Save names &amp; colors</button></div>
  </div>
</div>

<div class="overlay" id="addColumnOverlay" onclick="if(event.target===this)closeModal('addColumnOverlay')">
  <div class="modal">
    <div class="modal-head"><div><div class="modal-id">COLUMN</div><div class="modal-title">Add Custom Column</div></div><button class="close-btn" onclick="closeModal('addColumnOverlay')">×</button></div>
    <div class="form-row"><label>Name</label><input type="text" id="aColName" placeholder="e.g. Awaiting Approval"></div>
    <div class="form-row"><label>Color</label><input type="color" id="aColColor" value="#888888"></div>
    <div class="form-row"><label>Client scope</label><select id="aColClient"></select></div>
    <div class="modal-actions"><button class="btn-cancel" onclick="closeModal('addColumnOverlay')">Cancel</button><button class="btn-save" onclick="saveNewColumn()">Add Column</button></div>
  </div>
</div>

<div class="overlay" id="newClientOverlay" onclick="if(event.target===this)closeModal('newClientOverlay')">
  <div class="modal nc-modal">
    <div class="modal-head"><div><div class="modal-id">WORKSPACE</div><div class="modal-title">Create New Client</div></div><button class="close-btn" onclick="closeModal('newClientOverlay')">×</button></div>
    <div class="form-row"><label>Client name (slug)</label><input type="text" id="ncName" placeholder="e.g. acme-corp" autocomplete="off"></div>
    <div class="nc-hint">Lowercase letters, numbers and hyphens. Creates <code>clients/&lt;name&gt;/</code>.</div>
    <div class="nc-section-head">Files to create <span class="nc-sub">(select &amp; edit default content)</span></div>
    <div class="nc-list" id="ncFiles"></div>
    <div class="nc-section-head">Workspace options</div>
    <div class="nc-list" id="ncOptions">
      <label class="nc-item"><input type="checkbox" id="ncAgent" checked><span>Register dedicated sub-agent <code>.opencode/agents/&lt;name&gt;.md</code></span><button type="button" class="nc-edit-btn" onclick="toggleNcEditor('ncAgentBox')">Edit</button></label>
      <div class="nc-editor" id="ncAgentBox" hidden><textarea id="ncAgentContent" rows="5" spellcheck="false"></textarea></div>
      <label class="nc-item"><input type="checkbox" id="ncGit" checked><span>Initialize local Git repository with initial snapshot</span></label>
      <label class="nc-item"><input type="checkbox" id="ncAuth"><span>Open terminal &amp; run <code>hs account auth</code> (optional, after creation)</span></label>
    </div>
    <div class="nc-error" id="ncError" hidden></div>
    <div class="modal-actions"><button class="btn-cancel" onclick="closeModal('newClientOverlay')">Cancel</button><button class="btn-save" id="ncSubmit" onclick="submitNewClient()">Create Client</button></div>
  </div>
</div>

<div class="overlay" id="styleOverlay" onclick="if(event.target===this){discardStyle();closeModal('styleOverlay')}">
  <div class="modal">
    <div class="modal-head"><div><div class="modal-id">PERSONALIZE</div><div class="modal-title">Custom Styling</div></div><button class="close-btn" onclick="discardStyle();closeModal('styleOverlay')">×</button></div>

    <label class="field-label">Mode <span class="rval">2 options</span></label>
    <div class="theme-switch" id="styleModeSwitch">
      <button class="theme-btn active" id="styleLight" onclick="setTheme('light')"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="5"/><path d="M12 1v2M12 21v2M4.2 4.2l1.4 1.4M18.4 18.4l1.4 1.4M1 12h2M21 12h2"/></svg>Light</button>
      <button class="theme-btn" id="styleDark" onclick="setTheme('dark')"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 12.8A9 9 0 1111.2 3a7 7 0 009.8 9.8z"/></svg>Dark</button>
    </div>

    <label class="field-label">Color hue <span class="rval" id="hueVal">12°</span></label>
    <div class="hue-row">
      <input type="range" id="hueRange" min="0" max="360" value="12" oninput="previewStyle()">
      <span class="hue-preview" id="huePreview"></span>
    </div>
    <div class="hue-presets">
      <button title="Orange" onclick="setHue(12)" style="--p:12"></button>
      <button title="Blue" onclick="setHue(210)" style="--p:210"></button>
      <button title="Green" onclick="setHue(145)" style="--p:145"></button>
      <button title="Purple" onclick="setHue(275)" style="--p:275"></button>
      <button title="Red" onclick="setHue(350)" style="--p:350"></button>
      <button title="Amber" onclick="setHue(35)" style="--p:35"></button>
    </div>

    <label class="field-label">Title font size <span class="rval" id="titleFsVal">18px</span></label>
    <input type="range" id="titleFsRange" min="14" max="34" value="18" oninput="previewStyle()" style="width:100%">

    <label class="field-label">Body font size <span class="rval" id="bodyFsVal">14px</span></label>
    <input type="range" id="bodyFsRange" min="11" max="20" value="14" oninput="previewStyle()" style="width:100%">

    <label class="field-label">Title text color <span class="rval" id="titleColorVal">Theme default</span></label>
    <div class="color-row">
      <input type="color" id="titleColor" value="#e8edf5" oninput="previewStyle()" aria-label="Title text color">
      <button class="tool-btn" onclick="clearTitleColor()">Use theme default</button>
    </div>

    <label class="field-label">Body text color <span class="rval" id="bodyColorVal">Theme default</span></label>
    <div class="color-row">
      <input type="color" id="bodyColor" value="#e8edf5" oninput="previewStyle()" aria-label="Body text color">
      <button class="tool-btn" onclick="clearBodyColor()">Use theme default</button>
    </div>

    <div class="style-sample"><div class="sample-title">Aa — Task title preview</div><div class="sample-body">The quick brown fox jumps over the lazy dog. 0123456789</div></div>
    <div class="style-note">Changes preview live. Press <b>Save &amp; Apply</b> to remember them across reloads.</div>

    <div class="modal-actions"><button class="btn-cancel" onclick="resetStyle()">Reset to default</button><button class="btn-save" onclick="saveStyle()">Save &amp; Apply</button></div>
  </div>
</div>

<!-- Global delete confirmation: hold Delete for 3 seconds to confirm -->
<div class="overlay" id="deleteOverlay" onclick="if(event.target===this) cancelDeleteModal()">
  <div class="modal del-modal" role="alertdialog" aria-labelledby="delTitle" aria-describedby="delMessage">
    <div class="modal-head"><div><div class="modal-id">CONFIRM DELETE</div><div class="modal-title" id="delTitle">Delete item?</div></div><button class="close-btn" id="delCloseBtn" onclick="cancelDeleteModal()" aria-label="Close">×</button></div>
    <div class="del-message" id="delMessage">This cannot be undone.</div>
    <div class="del-hint">Hold <b>Delete</b> for 3 seconds to confirm.</div>
    <div class="modal-actions">
      <button class="btn-cancel" id="delKeepBtn" onclick="cancelDeleteModal()">Keep It</button>
      <button class="btn-del-hold" id="delHoldBtn" type="button"
              onpointerdown="startDeleteHold(event)" onpointerup="stopDeleteHold()" onpointercancel="stopDeleteHold()" onpointerleave="stopDeleteHold()"
              onkeydown="deleteHoldKey(event)" onkeyup="stopDeleteHold()" onblur="stopDeleteHold()"
              aria-label="Hold for 3 seconds to delete">
        <span class="del-fill" id="delFill"></span><span class="del-label" id="delLabel">Delete</span>
      </button>
    </div>
  </div>
</div>

<!-- Global web prompt (replaces native prompt) -->
<div class="overlay" id="promptOverlay" onclick="if(event.target===this) closePromptModal(null)">
  <div class="modal" role="dialog" aria-labelledby="pmTitle">
    <div class="modal-head"><div><div class="modal-id">INPUT</div><div class="modal-title" id="pmTitle">Enter value</div></div><button class="close-btn" onclick="closePromptModal(null)" aria-label="Close">×</button></div>
    <div class="del-message" id="pmMessage"></div>
    <input class="dlg-input" type="text" id="pmInput" autocomplete="off" onkeydown="if(event.key==='Enter')closePromptModal(this.value)">
    <div class="modal-actions"><button class="btn-cancel" onclick="closePromptModal(null)">Cancel</button><button class="btn-save" onclick="closePromptModal(document.getElementById('pmInput').value)">OK</button></div>
  </div>
</div>

<!-- Global web notice (replaces native alert) -->
<div class="overlay" id="noticeOverlay" onclick="if(event.target===this) closeModal('noticeOverlay')">
  <div class="modal" role="alertdialog" aria-labelledby="ntTitle">
    <div class="modal-head"><div><div class="modal-id">NOTICE</div><div class="modal-title" id="ntTitle">Notice</div></div><button class="close-btn" onclick="closeModal('noticeOverlay')" aria-label="Close">×</button></div>
    <div class="del-message" id="ntMessage"></div>
    <div class="modal-actions"><button class="btn-save" onclick="closeModal('noticeOverlay')">OK</button></div>
  </div>
</div>

<div class="toast" id="toast"></div>

<script>
const COLS = [
  {key:'backlog', label:'Backlog',   color:'var(--c-backlog)', statuses:['queue','next']},
  {key:'progress',label:'In Progress',color:'var(--c-progress)',statuses:['progress']},
  {key:'review',  label:'Revision',   color:'var(--c-review)',   statuses:['review']},
  {key:'blocked', label:'Blocked',    color:'var(--c-blocked)',  statuses:['blocked']},
  {key:'done',    label:'Done',       color:'var(--c-done)',     statuses:['done']},
];
const DEFAULT_COL_LABELS = COLS.map(c=>c.label);
const COL_KEY = 'hubCols';
const COL_COLOR_KEY = 'hubColColors';
const DEFAULT_COL_COLORS = {backlog:'#f2711c',progress:'#e0a800',review:'#8b46c7',blocked:'#d64545',done:'#2e9e5b'};
function loadColNames(){ try{ return JSON.parse(localStorage.getItem(COL_KEY)||'{}')||{}; }catch(e){ return {}; } }
function persistColNames(){
  const o={}; COLS.forEach(c=>o[c.key]=c.label);
  try{ localStorage.setItem(COL_KEY,JSON.stringify(o)); }catch(e){}
}
function loadColColors(){
  try{
    const o=JSON.parse(localStorage.getItem(COL_COLOR_KEY)||'{}')||{}, out={};
    COLS.forEach(c=>{ const v=o[c.key]; if(typeof v==='string' && /^#[0-9a-f]{6}$/i.test(v)) out[c.key]=v; });
    return out;
  }catch(e){ return {}; }
}
let COL_COLORS = loadColColors();
function persistColColors(){ try{ localStorage.setItem(COL_COLOR_KEY,JSON.stringify(COL_COLORS)); }catch(e){} }
function colColor(c){ return COL_COLORS[c.key]||c.color; }
function colColorHex(c){ return COL_COLORS[c.key]||DEFAULT_COL_COLORS[c.key]||'#888888'; }
function setColColor(key,hex){
  if(!/^#[0-9a-f]{6}$/i.test(hex)) return;
  COL_COLORS[key]=hex; persistColColors();
  const el=document.getElementById('rc-'+key); if(el) el.value=hex;
  renderAll(); toast('Column color changed');
}
(function initColNames(){
  const n=loadColNames();
  COLS.forEach(c=>{ const v=n[c.key]; if(typeof v==='string' && v.trim()) c.label=v.trim(); });
})();
function setColName(key,val){
  const col=COLS.find(c=>c.key===key); if(!col) return;
  col.label=val; persistColNames(); renderBoard(); toast('Column renamed to '+val);
}
function inlineRename(key){
  const span=document.querySelector('.col-name[data-key="'+key+'"]');
  if(!span || span.querySelector('input')) return;
  const input=document.createElement('input');
  input.className='col-rename-input'; input.value=span.textContent||'';
  span.textContent=''; span.appendChild(input); input.focus(); input.select();
  let done=false;
  const finish=(save)=>{
    if(done) return; done=true;
    const v=input.value.trim();
    if(save && v) setColName(key,v); else renderBoard();
  };
  input.onkeydown=(e)=>{ if(e.key==='Enter'){e.preventDefault();finish(true);} else if(e.key==='Escape'){e.preventDefault();finish(false);} };
  input.onblur=()=>finish(true);
}
function openRenameModal(){
  COLS.forEach(c=>{
    const n=document.getElementById('rn-'+c.key), col=document.getElementById('rc-'+c.key);
    if(n) n.value=c.label;
    if(col) col.value=colColorHex(c);
  });
  showModal('renameOverlay');
}
function saveAllColNames(){
  const values={}, colors={};
  for(const c of COLS){
    const el=document.getElementById('rn-'+c.key), v=el?el.value.trim():'';
    if(!v){ showNotice('Column names cannot be empty'); if(el) el.focus(); return; }
    values[c.key]=v;
    const ce=document.getElementById('rc-'+c.key), hex=ce?ce.value:'';
    if(/^#[0-9a-f]{6}$/i.test(hex)) colors[c.key]=hex;
  }
  COLS.forEach(c=>c.label=values[c.key]);
  COL_COLORS=colors;
  persistColNames(); persistColColors();
  closeModal('renameOverlay'); renderAll(); toast('Column names & colors saved');
}
function resetColNames(){
  COLS.forEach((c,i)=>c.label=DEFAULT_COL_LABELS[i]);
  COL_COLORS={};
  persistColNames(); persistColColors();
  closeModal('renameOverlay'); renderAll(); toast('Column names & colors reset');
}
const STATUS_LABEL = {queue:'Backlog',next:'Next',progress:'In Progress',review:'Revision',blocked:'Blocked',done:'Done'};
const VIEW_TITLES = {board:'Workspace Board',list:'Task List',daily:'Daily Checklist',activity:'Activity',updates:'All Updates',support:'Customer Support',settings:'Settings',calendar:'Calendar',gantt:'Gantt',table:'Table'};
let STATE = {tasks:[],clients:[],routine:[],checklist:{}};
let activeClient = 'all';
let currentView = 'board';
let currentSort = localStorage.getItem('hubSort') || 'default';
function changeSort(val){
  currentSort = val;
  localStorage.setItem('hubSort', val);
  toast('Sorted by ' + val);
  renderAll();
}
let currentDetailId = null;

/* ---------- theme + custom styling (persisted in localStorage) ---------- */
const STYLE_KEY='hubStyle';
const DEFAULT_STYLE={mode:'light',hue:12,titleFs:18,bodyFs:14,textColor:null,titleColor:null};
let STYLE=Object.assign({},DEFAULT_STYLE);
function clampNum(v,min,max,def){ v=Number(v); return (isFinite(v)&&v>=min&&v<=max)?v:def; }
function hexOrNull(v){ return (typeof v==='string' && /^#[0-9a-f]{6}$/i.test(v)) ? v : null; }
function setTheme(t){
  const dark=t==='dark';
  document.getElementById('htmlRoot').classList.toggle('dark',dark);
  document.getElementById('btnLight').classList.toggle('active',!dark);
  document.getElementById('btnDark').classList.toggle('active',dark);
  const ml=document.getElementById('styleLight'), md=document.getElementById('styleDark');
  if(ml){ml.classList.toggle('active',!dark); md.classList.toggle('active',dark);}
  STYLE.mode=dark?'dark':'light';
  try{localStorage.setItem('hubTheme',t);}catch(e){}
}
function loadStyle(){
  try{
    const raw=localStorage.getItem(STYLE_KEY);
    if(raw){
      const s=JSON.parse(raw);
      return {
        mode:s.mode==='dark'?'dark':'light',
        hue:clampNum(s.hue,0,360,12),
        titleFs:clampNum(s.titleFs,14,34,18),
        bodyFs:clampNum(s.bodyFs,11,20,14),
        textColor:hexOrNull(s.textColor),
        titleColor:hexOrNull(s.titleColor)
      };
    }
  }catch(e){}
  return Object.assign({},DEFAULT_STYLE,{mode:localStorage.getItem('hubTheme')==='dark'?'dark':'light'});
}
function applyStyle(s,persist){
  STYLE={
      mode:s.mode==='dark'?'dark':'light',
      hue:clampNum(s.hue,0,360,12),
      titleFs:clampNum(s.titleFs,14,34,18),
      bodyFs:clampNum(s.bodyFs,11,20,14),
      textColor:hexOrNull(s.textColor),
      titleColor:hexOrNull(s.titleColor)
  };
  const root=document.documentElement;
  root.style.setProperty('--hue',STYLE.hue);
  root.style.setProperty('--title-fs',STYLE.titleFs+'px');
  root.style.setProperty('--body-fs',STYLE.bodyFs+'px');
  // Only override colors when the user picked one; otherwise let the theme decide.
  if(STYLE.textColor) root.style.setProperty('--text',STYLE.textColor);
  else root.style.removeProperty('--text');
  if(STYLE.titleColor) root.style.setProperty('--title-color',STYLE.titleColor);
  else root.style.removeProperty('--title-color');
  setTheme(STYLE.mode);
  if(persist) try{localStorage.setItem(STYLE_KEY,JSON.stringify(STYLE));}catch(e){}
}
function themeVar(name){
  return (getComputedStyle(document.documentElement).getPropertyValue(name)||'').trim() || '#e8edf5';
}
function setPicker(id,hex,fallback){
  const el=document.getElementById(id); if(!el) return;
  el.value = hex || fallback || '#e8edf5';
  el.dataset.custom = hex ? '1' : '0';
}
function getPicker(id){
  const el=document.getElementById(id);
  return (el && el.dataset.custom==='1') ? el.value : null;
}
function clearTitleColor(){ setPicker('titleColor',null,themeVar('--text')); syncStyleLabels(); previewStyle(); }
function clearBodyColor(){ setPicker('bodyColor',null,themeVar('--text')); syncStyleLabels(); previewStyle(); }
function syncStyleLabels(){
  const h=+document.getElementById('hueRange').value,
        t=+document.getElementById('titleFsRange').value,
        b=+document.getElementById('bodyFsRange').value;
  document.getElementById('hueVal').textContent=h+'°';
  document.getElementById('titleFsVal').textContent=t+'px';
  document.getElementById('bodyFsVal').textContent=b+'px';
  document.getElementById('huePreview').style.background='hsl('+h+',100%,68%)';
  document.getElementById('titleColorVal').textContent=getPicker('titleColor')||'Theme default';
  document.getElementById('bodyColorVal').textContent=getPicker('bodyColor')||'Theme default';
}
function previewStyle(){
  syncStyleLabels();
  const root=document.documentElement;
  root.style.setProperty('--hue',document.getElementById('hueRange').value);
  root.style.setProperty('--title-fs',document.getElementById('titleFsRange').value+'px');
  root.style.setProperty('--body-fs',document.getElementById('bodyFsRange').value+'px');
  const tc=getPicker('titleColor'), bc=getPicker('bodyColor');
  if(tc) root.style.setProperty('--title-color',tc); else root.style.removeProperty('--title-color');
  if(bc) root.style.setProperty('--text',bc); else root.style.removeProperty('--text');
}
function setHue(h){ document.getElementById('hueRange').value=h; previewStyle(); }
function discardStyle(){ applyStyle(STYLE,false); }
function openStyleModal(){
  document.getElementById('hueRange').value=STYLE.hue;
  document.getElementById('titleFsRange').value=STYLE.titleFs;
  document.getElementById('bodyFsRange').value=STYLE.bodyFs;
  setTheme(STYLE.mode);
  setPicker('titleColor', STYLE.titleColor, themeVar('--title-color'));
  setPicker('bodyColor', STYLE.textColor, themeVar('--text'));
  previewStyle();
  showModal('styleOverlay');
}
function saveStyle(){
  applyStyle({mode:STYLE.mode,hue:+document.getElementById('hueRange').value,
              titleFs:+document.getElementById('titleFsRange').value,
              bodyFs:+document.getElementById('bodyFsRange').value,
              textColor:getPicker('bodyColor'),
              titleColor:getPicker('titleColor')},true);
  closeModal('styleOverlay'); toast('Styling saved');
}
function resetStyle(){
  document.getElementById('hueRange').value=DEFAULT_STYLE.hue;
  document.getElementById('titleFsRange').value=DEFAULT_STYLE.titleFs;
  document.getElementById('bodyFsRange').value=DEFAULT_STYLE.bodyFs;
  setPicker('titleColor',null,themeVar('--title-color'));
  setPicker('bodyColor',null,themeVar('--text'));
  setTheme(DEFAULT_STYLE.mode); previewStyle();
}
try{ applyStyle(loadStyle(),false); }catch(e){ setTheme('light'); }
try{ const sel = document.getElementById('sortSelect'); if(sel) sel.value = currentSort; }catch(e){}
    // Ensure sort select reflects currentSort on any state update or view render
    const selInit = document.getElementById('sortSelect'); if(selInit) selInit.value = currentSort;

/* ---------- data ---------- */
async function fetchState(){
  try{
    const res = await fetch('/api/state');
    STATE = await res.json();
    renderClientsNav();
    renderChips();
    renderChecklist();
    renderAll();
  }catch(e){ console.error(e); }
}
function refreshData(){ fetchState(); toast('Refreshed'); }
setInterval(()=>{ if(!pointerDrag) fetchState(); }, 10000);

const CUSTOM_COL_KEY = 'hubCustomCols';
function loadCustomCols(){ try{ return JSON.parse(localStorage.getItem(CUSTOM_COL_KEY)||'[]')||[]; }catch(e){ return []; } }
function persistCustomCols(cols){ try{ localStorage.setItem(CUSTOM_COL_KEY,JSON.stringify(cols)); }catch(e){} }
let CUSTOM_COLS = loadCustomCols();

function openAddColumnModal(){
    const sel = document.getElementById('aColClient');
    sel.innerHTML = '<option value="all">All Clients</option>' + clientNames().map(n => `<option value="${esc(n)}">${esc(n)}</option>`).join('');
    showModal('addColumnOverlay');
}
function saveNewColumn(){
    const label = document.getElementById('aColName').value.trim();
    const color = document.getElementById('aColColor').value;
    const client = document.getElementById('aColClient').value;
    if(!label){ showNotice('Name required'); return; }
    const key = 'c-'+Date.now().toString(36);
    CUSTOM_COLS.push({key, label, color, client, statuses:[key], custom:true});
    persistCustomCols(CUSTOM_COLS);
    closeModal('addColumnOverlay');
    renderBoard(); toast('Column added');
    if(client !== 'all' && activeClient !== client) setActiveClient(client);
}
function deleteCustomColumn(key){
    const col = CUSTOM_COLS.find(c=>c.key===key);
    const label = col ? col.label : key;
    openDeleteModal('Delete column?', 'Delete column "'+label+'"? Tasks in it will move to Backlog.', async function(){
      if(col){
        const affected = STATE.tasks.filter(t=>col.statuses.includes(t.status));
        for(const t of affected){
          await fetch('/api/task-move',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({task_id:t.id,status:'queue'})});
        }
      }
      CUSTOM_COLS = CUSTOM_COLS.filter(c=>c.key!==key);
      persistCustomCols(CUSTOM_COLS);
      await fetchState(); toast('Column deleted');
    });
}
function filteredTasks(){
  let t = STATE.tasks.slice();
  if(activeClient!=='all') t = t.filter(x=>x.client===activeClient);
  const q = (document.getElementById('searchInput').value||'').toLowerCase();
  if(q) t = t.filter(x=>(x.title+' '+x.client+' '+(x.notes||'')).toLowerCase().includes(q));
  if(currentSort === 'priority'){
    const rank={urgent:0,high:1,normal:2,low:3};
    t.sort((a,b)=>(rank[a.priority?.toLowerCase()]??9)-(rank[b.priority?.toLowerCase()]??9));
  } else if(currentSort === 'title'){
    t.sort((a,b)=>(a.title||'').localeCompare(b.title||''));
  } else if(currentSort === 'due'){
    t.sort((a,b)=>{
      const da = a.due ? new Date(a.due) : new Date(8640000000000000);
      const db = b.due ? new Date(b.due) : new Date(8640000000000000);
      return da - db;
    });
  } else if(currentSort === 'newest'){
    t.sort((a,b)=>(b.id||'').localeCompare(a.id||''));
  } else if(activeClient === 'all'){
    /* Default dashboard: group merged cards by client (badge) while preserving order within each client. */
    t.sort((a,b)=>(a.client||'').localeCompare(b.client||''));
  }
  return t;
}
function esc(s){ return String(s==null?'':s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c])); }

function clientNames(){ return [...new Set(STATE.tasks.map(t=>t.client).concat(STATE.clients.map(c=>c.slug)))]; }
function updateTitle(){
  document.getElementById('viewTitle').textContent = (VIEW_TITLES[currentView]||currentView) + (activeClient!=='all'?' · '+activeClient:'');
  const ph=document.getElementById('placeholderTitle'); if(ph) ph.textContent = VIEW_TITLES[currentView]||currentView;
}
function setActiveClient(name){
  activeClient = name || 'all';
  document.querySelectorAll('.chip').forEach(c=>c.classList.toggle('active',c.dataset.client===activeClient));
  document.querySelectorAll('#clientsSubnav .nav-item').forEach(b=>b.classList.toggle('active',b.dataset.client===activeClient));
  updateTitle(); renderAll();
}
function renderClientsNav(){
  const nav = document.getElementById('clientsSubnav');
  const names = clientNames();
  nav.innerHTML = names.map(n=>`<button class="nav-item ${n===activeClient?'active':''}" data-client="${esc(n)}"><span class="dot"></span>${esc(n)}</button>`).join('');
  nav.querySelectorAll('.nav-item[data-client]').forEach(b=>b.onclick=()=>{
    if(currentView!=='list' && currentView!=='board') setView('board');
    setActiveClient(b.dataset.client);
  });
}
function renderChips(){
  const names = clientNames();
  const wrap = document.getElementById('clientChips');
  wrap.innerHTML = ['all',...names].map(n=>`<button class="chip ${n===activeClient?'active':''}" data-client="${esc(n)}">${n==='all'?'All':esc(n)}</button>`).join('');
  wrap.querySelectorAll('.chip[data-client]').forEach(c=>c.onclick=()=>{
    if(currentView!=='list' && currentView!=='board') setView('board');
    setActiveClient(c.dataset.client);
  });
}
function renderChecklist(){
  const list = document.getElementById('checkList');
  const routine = STATE.routine||[];
  list.innerHTML = routine.map((title,i)=>{
    const done = STATE.checklist['check_'+(i+1)]?.done;
    return `<label class="check-item ${done?'done':''}"><input type="checkbox" ${done?'checked':''} onchange="toggleCheck(${i+1},this.checked)">${esc(title)}</label>`;
  }).join('');
  const done = routine.filter((_,i)=>STATE.checklist['check_'+(i+1)]?.done).length;
  document.getElementById('checkCount').textContent = done+'/'+routine.length+' done';
}
function renderAll(){
  if(currentView==='board') renderBoard();
  else if(currentView==='list') renderList();
  else if(currentView==='calendar') renderCalendar();
  else if(currentView==='gantt') renderGantt();
  else if(currentView==='table') renderTable();
}

/* ---------- shared helpers for Calendar / Gantt / Table ---------- */
function statusColor(status){
  const col = [...COLS, ...CUSTOM_COLS].find(c=>c.statuses.includes(status));
  return col ? colColor(col) : 'var(--muted)';
}
function statusLabel(status){
  const col = [...COLS, ...CUSTOM_COLS].find(c=>c.statuses.includes(status));
  return (col ? col.label : null) || STATUS_LABEL[status] || status || 'Backlog';
}
function parseISO(s){
  if(!s) return null;
  const m = String(s).match(/^(\d{4})-(\d{2})-(\d{2})/);
  if(!m) return null;
  const d = new Date(+m[1], +m[2]-1, +m[3]);
  return isNaN(d.getTime()) ? null : d;
}
function toISO(d){
  const p = n => String(n).padStart(2,'0');
  return d.getFullYear()+'-'+p(d.getMonth()+1)+'-'+p(d.getDate());
}
function shortDate(s){ const d=parseISO(s); return d ? d.toLocaleDateString('en-US',{month:'short',day:'numeric'}) : (s||'—'); }
const DAY_MS = 86400000;
let calMonth = new Date(); calMonth.setDate(1);
function calShift(n){ calMonth = new Date(calMonth.getFullYear(), calMonth.getMonth()+n, 1); renderCalendar(); }
function calToday(){ calMonth = new Date(); calMonth.setDate(1); renderCalendar(); }

function renderCalendar(){
  const tasks = filteredTasks();
  const wrap = document.getElementById('calWrap');
  const y = calMonth.getFullYear(), m = calMonth.getMonth();
  const first = new Date(y, m, 1);
  const offset = (first.getDay()+6)%7; /* Monday-first */
  const start = new Date(y, m, 1-offset);
  const todayISO = toISO(new Date());
  const byDue = {};
  const unscheduled = [];
  tasks.forEach(t=>{
    const d = parseISO(t.due);
    if(d){ const k=toISO(d); (byDue[k]=byDue[k]||[]).push(t); }
    else unscheduled.push(t);
  });
  const dow = ['Mon','Tue','Wed','Thu','Fri','Sat','Sun'];
  let cells = dow.map(x=>`<div class="cal-dow">${x}</div>`).join('');
  for(let i=0;i<42;i++){
    const d = new Date(start.getFullYear(), start.getMonth(), start.getDate()+i);
    const iso = toISO(d);
    const items = byDue[iso]||[];
    const cls = ['cal-cell', (d.getMonth()!==m?'out':''), (iso===todayISO?'today':'')].join(' ');
    cells += `<div class="${cls}">
      <div class="cal-day ${iso===todayISO?'today':''}"><span>${d.getDate()}</span><button class="cal-add" onclick="quickAdd('queue',null,'${iso}')" title="Add task due ${iso}" aria-label="Add task due ${iso}">+</button></div>
      ${items.map(t=>`<button class="cal-chip" style="border-left-color:${statusColor(t.status)}" onclick="openDetail('${esc(t.id)}')" title="${esc(t.title)} (${esc(t.client)})">${esc(t.title)}</button>`).join('')}
    </div>`;
  }
  const monthName = calMonth.toLocaleDateString('en-US',{month:'long',year:'numeric'});
  wrap.innerHTML = `<div class="dv-head">
    <div class="dv-title">Calendar — ${monthName}</div>
    <span class="dv-sub">${tasks.length} task${tasks.length===1?'':'s'} · ${tasks.length-unscheduled.length} with due dates</span>
    <button class="dv-btn" onclick="calShift(-1)" aria-label="Previous month">‹</button>
    <button class="dv-btn" onclick="calToday()">Today</button>
    <button class="dv-btn" onclick="calShift(1)" aria-label="Next month">›</button>
  </div>
  <div class="cal-grid">${cells}</div>
  ${unscheduled.length?`<div class="dv-section">No due date (${unscheduled.length})</div><div class="dv-unsched">${unscheduled.map(t=>`<button class="cal-chip" style="border-left-color:${statusColor(t.status)};max-width:260px" onclick="openDetail('${esc(t.id)}')" title="${esc(t.title)} (${esc(t.client)})">${esc(t.title)}</button>`).join('')}</div>`:''}`;
}

let ganttZoom = 28;
function ganttSetZoom(w){ ganttZoom=w; renderGantt(); }
function renderGantt(){
  const tasks = filteredTasks();
  const wrap = document.getElementById('ganttWrap');
  if(!tasks.length){ wrap.innerHTML='<div class="dv-empty">No tasks to show in Gantt.</div>'; return; }
  const rows = tasks.map(t=>{
    const due = parseISO(t.due);
    const start = parseISO(t.started) || parseISO(t.created);
    let a = start || due, b = due || start;
    if(!a || !b){ a = b = parseISO(t.created) || new Date(); }
    if(a > b){ const tmp=a; a=b; b=tmp; }
    return {t, a, b};
  });
  const min = new Date(Math.min(...rows.map(r=>r.a.getTime())) - 2*DAY_MS);
  const max = new Date(Math.max(...rows.map(r=>r.b.getTime())) + 3*DAY_MS);
  min.setHours(0,0,0,0); max.setHours(0,0,0,0);
  const total = Math.min(240, Math.max(14, Math.round((max-min)/DAY_MS)));
  let months = '', days = '';
  const monthSpans = {};
  for(let i=0;i<total;i++){
    const d = new Date(min.getTime()+i*DAY_MS);
    const key = d.getFullYear()+'-'+d.getMonth();
    monthSpans[key] = (monthSpans[key]||0)+1;
    const wk = d.getDay()===0||d.getDay()===6;
    const today = toISO(d)===toISO(new Date());
    days += `<div class="gantt-day ${wk?'weekend':''} ${today?'today':''}" title="${toISO(d)}">${d.getDate()}</div>`;
  }
  Object.entries(monthSpans).forEach(([key,count])=>{
    const [y,m]=key.split('-').map(Number);
    months += `<div class="gantt-month" style="min-width:${count*ganttZoom}px">${new Date(y,m,1).toLocaleDateString('en-US',{month:'short',year:'numeric'})}</div>`;
  });
  const todayOffset = Math.round((new Date(new Date().getFullYear(),new Date().getMonth(),new Date().getDate())-min)/DAY_MS);
  const body = rows.map(({t,a,b})=>{
    const left = Math.max(0, Math.round((a-min)/DAY_MS));
    const span = Math.max(1, Math.round((b-a)/DAY_MS)+1);
    const trackCells = Array.from({length:total},(_,i)=>{
      const d = new Date(min.getTime()+i*DAY_MS);
      const wk = d.getDay()===0||d.getDay()===6;
      return `<div class="gantt-cell ${wk?'weekend':''}"></div>`;
    }).join('');
    return `<div class="gantt-row">
      <div class="gantt-task" onclick="openDetail('${esc(t.id)}')" title="${esc(t.title)}"><b>${esc(t.title)}</b><small>${esc(t.client)} · ${esc(t.due||'no due')}</small></div>
      <div class="gantt-track" style="width:${total*ganttZoom}px">${trackCells}
        <div class="gantt-bar" style="left:${left*ganttZoom}px;width:${Math.max(ganttZoom,span*ganttZoom-2)}px;background:${statusColor(t.status)}" onclick="openDetail('${esc(t.id)}')" title="${esc(t.title)} · ${toISO(a)} → ${toISO(b)}">${esc(shortDate(toISO(a)))}${toISO(a)!==toISO(b)?' → '+esc(shortDate(toISO(b))):''}</div>
      </div>
    </div>`;
  }).join('');
  const dayCells = Array.from({length:total},(_,i)=>{
    const d = new Date(min.getTime()+i*DAY_MS);
    const wk = d.getDay()===0||d.getDay()===6;
    const today = toISO(d)===toISO(new Date());
    return `<div class="gantt-day ${wk?'weekend':''} ${today?'today':''}" style="width:${ganttZoom}px;min-width:${ganttZoom}px" title="${toISO(d)}">${d.getDate()}</div>`;
  }).join('');
  wrap.innerHTML = `<div class="dv-head">
    <div class="dv-title">Gantt Timeline</div>
    <span class="dv-sub">${tasks.length} task${tasks.length===1?'':'s'} · ${toISO(min)} → ${toISO(new Date(min.getTime()+(total-1)*DAY_MS))}</span>
    <button class="dv-btn ${ganttZoom===28?'active':''}" onclick="ganttSetZoom(28)">Day</button>
    <button class="dv-btn ${ganttZoom===14?'active':''}" onclick="ganttSetZoom(14)">Compact</button>
  </div>
  <div class="gantt-scroll">
    <div class="gantt-head"><div class="gantt-label-col">Task / Client</div><div><div class="gantt-months" style="width:${total*ganttZoom}px">${months}</div><div class="gantt-days" style="width:${total*ganttZoom}px">${dayCells}</div></div></div>
    ${body}
  </div>`;
}

let tableSort = {key:'due', dir:'asc'};
function tableSortBy(key){
  tableSort = {key, dir:(tableSort.key===key && tableSort.dir==='asc')?'desc':'asc'};
  renderTable();
}
function renderTable(){
  const tasks = filteredTasks().slice();
  const wrap = document.getElementById('tableWrap');
  const {key,dir} = tableSort;
  const rank={urgent:0,high:1,normal:2,low:3};
  tasks.sort((a,b)=>{
    let va=a[key], vb=b[key];
    if(key==='priority'){ va=rank[(va||'normal').toLowerCase()]??9; vb=rank[(vb||'normal').toLowerCase()]??9; }
    else if(key==='status'){ va=statusLabel(va); vb=statusLabel(vb); }
    else if(key==='due'||key==='created'){ va=parseISO(va)?parseISO(va).getTime():8640000000000000; vb=parseISO(vb)?parseISO(vb).getTime():8640000000000000; }
    else { va=String(va||'').toLowerCase(); vb=String(vb||'').toLowerCase(); }
    return (va<vb?-1:va>vb?1:0)*(dir==='asc'?1:-1);
  });
  const cols=[['id','ID'],['client','Client'],['title','Title'],['status','Status'],['priority','Priority'],['due','Due'],['created','Created'],['notes','Notes']];
  const arrow=dir==='asc'?'▲':'▼';
  const head = cols.map(([k,label])=>`<th class="sortable ${key===k?'sorted':''}" onclick="tableSortBy('${k}')" aria-sort="${key===k?(dir==='asc'?'ascending':'descending'):'none'}">${label}<span class="arrow">${key===k?arrow:'↕'}</span></th>`).join('');
  if(!tasks.length){ wrap.innerHTML='<div class="dv-empty">No tasks match the current filter.</div>'; return; }
  const body = tasks.map(t=>{
    const pri=(t.priority||'normal').toLowerCase();
    return `<tr onclick="openDetail('${esc(t.id)}')">
      <td style="font-family:monospace;color:var(--muted)">${esc(t.id)}</td>
      <td>${esc(t.client)}</td>
      <td class="title-cell"><b>${esc(t.title)}</b>${t.blocker?'<small>⚠ '+esc(t.blocker)+'</small>':''}</td>
      <td><span class="pill" style="background:${statusColor(t.status)}">${esc(statusLabel(t.status))}</span></td>
      <td><span class="tag-pri pri-${pri}">${esc(t.priority||'normal')}</span></td>
      <td>${esc(shortDate(t.due))}</td>
      <td style="color:var(--muted)">${esc((t.created||'—').replace('T',' ').slice(0,10))}</td>
      <td style="color:var(--muted);max-width:260px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis" title="${esc(t.notes||'')}">${esc((t.notes||'—').slice(0,80))}</td>
    </tr>`;
  }).join('');
  wrap.innerHTML = `<div class="dv-head"><div class="dv-title">Table</div><span class="dv-sub">${tasks.length} task${tasks.length===1?'':'s'} · click a column header to sort, click a row for details</span></div>
  <table><thead><tr>${head}</tr></thead><tbody>${body}</tbody></table>`;
}

function cardHtml(t){
  const pri = (t.priority||'normal').toLowerCase();
  const note = (t.notes||'').trim();
  const blk = (t.blocker||'').trim();
  const initials = (t.client||'?').slice(0,2).toUpperCase();
  // Get all possible statuses including custom ones
  const allCols = [...COLS, ...CUSTOM_COLS];
  const statusLabels = {queue:'Backlog', next:'Next', progress:'In Progress', review:'Revision', blocked:'Blocked', done:'Done'};
  allCols.forEach(c => {
      c.statuses.forEach(s => {
          if(!statusLabels[s]) statusLabels[s] = c.label;
      });
  });
  
  const moveOpts = allCols.flatMap(c=>c.statuses.map(s=>`<option value="${s}" ${s===t.status?'selected':''}>${statusLabels[s]||s}</option>`)).join('');
  
  return `<div class="card" id="card-${t.id}" tabindex="0" role="listitem" aria-label="Task: ${esc(t.title)}. Client ${esc(t.client)}. Drag to move or use Ctrl+arrow keys." onmousedown="cardMouseDown(event,'${esc(t.id)}')" onkeydown="cardKey(event,'${esc(t.id)}')">
    <button class="card-del" draggable="false" onclick="event.stopPropagation();deleteTask('${esc(t.id)}')" title="Delete task" aria-label="Delete task">×</button>
    <div class="card-crumb" onclick="event.stopPropagation()">Client Projects <span class="sep">›</span> ${esc(t.client)}<span class="card-tools"><button class="card-move-btn" onclick="event.stopPropagation();moveCardUp('${esc(t.id)}')" title="Move card up" aria-label="Move card up">▲</button><button class="card-move-btn" onclick="event.stopPropagation();moveCardDown('${esc(t.id)}')" title="Move card down" aria-label="Move card down">▼</button></span></div>
    <div class="card-main" role="button" tabindex="0" onclick="cardClick('${esc(t.id)}')" onkeydown="cardKey(event,'${esc(t.id)}')">
      <div class="card-title">${esc(t.title)}</div>
      ${note?`<div class="card-desc">${esc(note)}</div>`:''}
    </div>
    <div class="card-foot" onclick="event.stopPropagation()">
      <span class="tag tag-client">${esc(t.client)}</span>
      <span class="tag-pri pri-${pri}">${esc(t.priority||'normal')}</span>
      ${blk?'<span class="tag-pri pri-high" title="Blocked">⚠ blocked</span>':''}
      <span class="card-meta"><span class="avatar">${esc(initials)}</span>${note||blk?'💬':''}</span>
    </div>
    <select class="card-move" draggable="false" onclick="event.stopPropagation()" onchange="moveTask('${esc(t.id)}',this.value,this)">${moveOpts}</select>
  </div>`;
}
function renderBoard(){
  const tasks = filteredTasks();
  const board = document.getElementById('board');
  const unionView = activeClient === 'all';
  /* Union of default columns + every custom column across all clients on the Dashboard. */
  const allCols = [...COLS, ...CUSTOM_COLS.filter(c => unionView || c.client === 'all' || c.client === activeClient)];
  board.innerHTML = allCols.map(c=>{
    const items = tasks.filter(t=>c.statuses.includes(t.status));
    const isCustom = !!c.custom;
    const scopeBadge = (unionView && isCustom && c.client && c.client !== 'all')
      ? `<span class="col-scope" title="Column for ${esc(c.client)}">${esc(c.client)}</span>` : '';
    return `<div class="column" id="col-${c.key}">
      <div class="col-head" style="background:${colColor(c)}"><span class="c-dot"></span>${!isCustom ? `<label class="col-color-pick" title="Change column color"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M2 22l1-4L13 8l3 3L6 21l-4 1z"/><path d="M16 2l6 6-3 3-6-6z"/></svg><input type="color" value="${colColorHex(c)}" onchange="setColColor('${c.key}',this.value)" aria-label="Change column color"></label>` : ''}<span class="col-name" data-key="${c.key}" title="Double-click to rename" ondblclick="inlineRename('${c.key}')">${esc(c.label)}</span>${scopeBadge}${!isCustom ? `<button class="col-edit" onclick="inlineRename('${c.key}')" title="Rename column">✎</button>` : `<button class="col-edit" onclick="deleteCustomColumn('${c.key}')" title="Delete column">×</button>`}<span class="col-count">${items.length}</span><button class="col-add" onclick="quickAdd('${c.statuses[0]}')">+</button></div>
      <div class="col-body" id="col-body-${c.key}" data-col="${c.key}" role="list" aria-label="${esc(c.label)} column">${items.length?items.map(cardHtml).join(''):'<div class="empty-col">No tasks</div>'}</div>
      <div style="padding:0 10px 10px"><button class="add-card" onclick="quickAdd('${c.statuses[0]}')">+ Add card</button></div>
    </div>`;
  }).join('');
}
function renderList(){
  const tasks = filteredTasks();
  const wrap = document.getElementById('listWrap');
  if(!tasks.length){ wrap.innerHTML='<div class="empty-col" style="padding:30px">No tasks match.</div>'; return; }
  wrap.innerHTML = `<table><thead><tr><th>ID</th><th>Client</th><th>Title</th><th>Priority</th><th>Status</th><th>Notes</th></tr></thead><tbody>${tasks.map(t=>{
    const col = COLS.find(c=>c.statuses.includes(t.status));
    const color = col?colColor(col):'var(--muted)';
    return `<tr onclick="openDetail('${esc(t.id)}')"><td style="font-family:monospace;color:var(--muted)">${esc(t.id)}</td><td>${esc(t.client)}</td><td><b>${esc(t.title)}</b></td><td>${esc(t.priority)}</td><td><span class="pill" style="background:${color}">${esc(STATUS_LABEL[t.status]||t.status)}</span></td><td style="color:var(--muted);max-width:260px">${esc((t.notes||'—').slice(0,60))}</td></tr>`;
  }).join('')}</tbody></table>`;
}

/* ---------- actions ---------- */
async function toggleCheck(num,done){
  await fetch('/api/check',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({num,done})});
  fetchState();
}
/* ---------- pointer-based card drag (works everywhere, incl. headless) ---------- */
let pointerDrag = null;
let justDragged = false;
function clearDropHints(){
  document.querySelectorAll('.col-body.drag-over').forEach(el=>el.classList.remove('drag-over'));
  document.querySelectorAll('.card.drop-before,.card.drop-after').forEach(el=>el.classList.remove('drop-before','drop-after'));
}
/* Top half of a card -> insert before it; bottom half -> insert after it. */
function dropTargetInfoAt(el, clientY, draggedId){
  if(!el || !el.closest) return null;
  const body = el.closest('.col-body');
  if(!body) return null;
  let before = null, hint = null;
  const card = el.closest('.card');
  if(card && card.id === 'card-'+draggedId) return null; /* dropped on itself -> no move */
  if(card){
    const r = card.getBoundingClientRect();
    if(clientY > r.top + r.height/2){
      const sibs = [...body.querySelectorAll('.card')].filter(c=>c.id !== 'card-'+draggedId);
      const i = sibs.indexOf(card);
      before = (i>=0 && i<sibs.length-1) ? sibs[i+1].id.replace('card-','') : null;
      hint = {card:card, cls:'drop-after'};
    } else {
      before = card.id.replace('card-','');
      hint = {card:card, cls:'drop-before'};
    }
  }
  const col = allVisibleCols().find(c=>c.key===body.dataset.col);
  return {body:body, before:before, status: col ? col.statuses[0] : null, hint:hint};
}
function cardMouseDown(e, id){
  if(e.button !== 0) return;
  if(e.target.closest('select,button')) return;
  pointerDrag = {id:id, card:e.currentTarget, x:e.clientX, y:e.clientY, active:false};
}
document.addEventListener('mousemove', function(e){
  if(!pointerDrag) return;
  const p = pointerDrag;
  if(!p.active){
    if(Math.abs(e.clientX-p.x) + Math.abs(e.clientY-p.y) < 8) return;
    p.active = true;
    p.card.classList.add('dragging');
    document.body.style.userSelect = 'none';
  }
  e.preventDefault();
  clearDropHints();
  const info = dropTargetInfoAt(document.elementFromPoint(e.clientX, e.clientY), e.clientY, p.id);
  if(!info) return;
  info.body.classList.add('drag-over');
  if(info.hint) info.hint.card.classList.add(info.hint.cls);
});
document.addEventListener('mouseup', function(e){
  if(!pointerDrag) return;
  const p = pointerDrag;
  pointerDrag = null;
  document.body.style.userSelect = '';
  p.card.classList.remove('dragging');
  clearDropHints();
  if(!p.active) return; /* it was a plain click, let openDetail run */
  e.preventDefault();
  justDragged = true;
  setTimeout(()=>{ justDragged = false; }, 300);
  const info = dropTargetInfoAt(document.elementFromPoint(e.clientX, e.clientY), e.clientY, p.id);
  if(info && info.status) applyCardMove(p.id, info.before, info.status, p.id);
});
function moveCardUp(id){
  const card = document.getElementById('card-'+id);
  if(!card) return;
  const body = card.closest('.col-body');
  if(!body) return;
  const sibs = [...body.querySelectorAll('.card')];
  const i = sibs.indexOf(card);
  if(i <= 0){ toast('Already first'); return; }
  const col = allVisibleCols().find(c=>c.key===body.dataset.col);
  applyCardMove(id, sibs[i-1].id.replace('card-',''), col ? col.statuses[0] : null, id);
}
function moveCardDown(id){
  const card = document.getElementById('card-'+id);
  if(!card) return;
  const body = card.closest('.col-body');
  if(!body) return;
  const sibs = [...body.querySelectorAll('.card')];
  const i = sibs.indexOf(card);
  if(i < 0 || i >= sibs.length-1){ toast('Already last'); return; }
  // Placing after the next sibling = insert before the one after it (or append at end).
  const before = (i+2 < sibs.length) ? sibs[i+2].id.replace('card-','') : null;
  const col = allVisibleCols().find(c=>c.key===body.dataset.col);
  applyCardMove(id, before, col ? col.statuses[0] : null, id);
}
function cardClick(id){ if(justDragged) return; openDetail(id); }
/* Drag ke turant baad browser jo click fire karta hai use capture phase me rok deta hai. */
document.addEventListener('click', function(e){
  if(justDragged){ e.preventDefault(); e.stopPropagation(); justDragged=false; }
}, true);
async function cardKey(e,id){
  if(e.key==='Enter' || e.key===' '){ e.preventDefault(); openDetail(id); return; }
  if(!e.ctrlKey || !e.key.startsWith('Arrow')) return;
  e.preventDefault();
  const card = document.getElementById('card-'+id);
  const body = card ? card.closest('.col-body') : null;
  if(!body) return;
  const t = findTask(id);
  const status = body.dataset.col ? (allVisibleCols().find(c=>c.key===body.dataset.col)||{statuses:[t.status]}).statuses[0] : t.status;
  let before = null, nextFocus = null;
  if(e.key==='ArrowLeft' || e.key==='ArrowRight'){
    const cols = allVisibleCols();
    const i = cols.findIndex(c=>c.key===body.dataset.col);
    const j = e.key==='ArrowLeft' ? i-1 : i+1;
    if(j<0 || j>=cols.length) return;
    before = null;
    nextFocus = id;
    return applyCardMove(id,before,cols[j].statuses[0],nextFocus);
  }
  const sibs = [...body.querySelectorAll('.card')];
  const i = sibs.indexOf(card);
  if(e.key==='ArrowUp' && i>0){ before = sibs[i-1].id.replace('card-',''); nextFocus=id; }
  else if(e.key==='ArrowDown' && i<sibs.length-2){ before = sibs[i+2].id.replace('card-',''); nextFocus=id; }
  else return;
  return applyCardMove(id,before,status,nextFocus);
}
function allVisibleCols(){
  return [...COLS, ...CUSTOM_COLS.filter(c=>activeClient==='all'||c.client==='all'||c.client===activeClient)];
}
async function applyCardMove(id,before,status,focusId){
  const t = findTask(id);
  let blocker=null;
  if(status==='blocked' && (!t || t.status!=='blocked')){
    blocker=await hubPrompt('Blocker reason:', 'Waiting on approval', 'Mark as Blocked');
    if(blocker===null) return;
  }
  const payload={task_id:id,before_id:before,status};
  if(blocker!==null) payload.blocker=blocker;
  await fetch('/api/task-reorder',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(payload)});
  await fetchState();
  if(focusId){ const el=document.getElementById('card-'+focusId); if(el) el.focus(); }
  toast('Card moved');
}
function deleteTask(id){
  const t = (typeof findTask==='function') ? findTask(id) : null;
  const label = t ? t.title : id;
  openDeleteModal('Delete task?', 'Delete task "'+label+'"? This cannot be undone.', async function(){
    try{
      const res = await fetch('/api/task-delete',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({task_id:id})});
      const out = await res.json();
      if(out.status==='ok'){
        const card = document.getElementById('card-'+id);
        if(card){
          card.classList.add('removing');
          setTimeout(()=>fetchState(), 220);
        } else { fetchState(); }
        toast('Task deleted');
      } else { toast('Could not delete task'); }
    }catch(e){ console.error(e); toast('Could not delete task'); }
  });
}
async function moveTask(id,status,sel){
  // 1) Record where the card currently is (FLIP technique)
  const oldCard = document.getElementById('card-'+id);
  const oldRect = oldCard ? oldCard.getBoundingClientRect() : null;

  let blocker=null;
  if(status==='blocked'){
    blocker=await hubPrompt('Blocker reason:', 'Waiting on approval', 'Mark as Blocked');
    if(blocker===null){ fetchState(); return; }
  }
  await fetch('/api/task-move',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({task_id:id,status,blocker})});
  await fetchState();  // board re-renders; card now lives in the new column

  // 2) Find the same card in its new position and fly it in from the old spot
  const newCard = document.getElementById('card-'+id);
  if(oldRect && newCard){
    const newRect = newCard.getBoundingClientRect();
    const dx = oldRect.left - newRect.left;
    const dy = oldRect.top - newRect.top;
    if(Math.abs(dx) > 1 || Math.abs(dy) > 1){
      newCard.animate([
        {transform:`translate(${dx}px,${dy}px) scale(1.04)`,opacity:.65,boxShadow:'0 14px 34px rgba(0,0,0,.28)',zIndex:10},
        {transform:'translate(0,0) scale(1)',opacity:1,boxShadow:'0 1px 3px rgba(16,24,40,.06)',zIndex:1}
      ],{duration:480,easing:'cubic-bezier(.2,.85,.25,1)'});
    }
  }
  toast('Task moved → '+(STATUS_LABEL[status]||status));
}
async function runAction(action){
  toast(action==='daily'?'Generating daily log...':'Syncing tracker...');
  await fetch('/api/run-action',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({action})});
  toast(action==='daily'?'Daily log generated':'Tracker synced'); fetchState();
}


/* ---------- modal ---------- */
function findTask(id){ return STATE.tasks.find(t=>t.id===id); }
function openDetail(id){
  const t=findTask(id); if(!t) return;
  currentDetailId=id;
  document.getElementById('dId').textContent=t.id;
  document.getElementById('dTitle').textContent=t.title;
  document.getElementById('dClient').textContent=t.client;
  document.getElementById('dStatus').textContent=STATUS_LABEL[t.status]||t.status;
  document.getElementById('dPriority').textContent=t.priority||'normal';
  document.getElementById('dDue').textContent=t.due||'—';
  document.getElementById('dCreated').textContent=(t.created||'—').replace('T',' ').slice(0,19);
  document.getElementById('dBlocker').textContent=t.blocker||'—';
  document.getElementById('dNotes').textContent=t.notes||'—';
  document.getElementById('dNotesEdit').value=t.notes||'';
  document.getElementById('dStatusSel').value=t.status;
  document.getElementById('dDueEdit').value=t.due||'';
  document.getElementById('dBlockerEdit').value=t.blocker||'';
  showModal('detailOverlay');
}
async function saveDetail(){
  const t=findTask(currentDetailId); if(!t) return;
  await fetch('/api/task-update',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({
    task_id:currentDetailId, title:t.title,
    notes:document.getElementById('dNotesEdit').value,
    blocker:document.getElementById('dBlockerEdit').value||null,
    status:document.getElementById('dStatusSel').value,
    due:document.getElementById('dDueEdit').value||null
  })});
  closeModal('detailOverlay'); toast('Task updated'); fetchState();
}
/* ---------- Global web dialogs & 3-second hold-to-delete ---------- */
const HOLD_MS = 3000;
let delAction = null, delHolding = false, delTimer = null;
function showNotice(msg, title){
  document.getElementById('ntTitle').textContent = title || 'Notice';
  document.getElementById('ntMessage').textContent = msg;
  showModal('noticeOverlay','ntTitle');
}
let promptResolve = null;
function hubPrompt(message, defaultVal, title){
  document.getElementById('pmTitle').textContent = title || 'Enter value';
  document.getElementById('pmMessage').textContent = message;
  const inp = document.getElementById('pmInput');
  inp.value = defaultVal || '';
  showModal('promptOverlay','pmInput');
  return new Promise(resolve => { promptResolve = resolve; });
}
function closePromptModal(value){
  if(!document.getElementById('promptOverlay').classList.contains('show')) return;
  closeModal('promptOverlay');
  const r = promptResolve; promptResolve = null;
  if(r) r(value);
}
function openDeleteModal(title, message, onConfirm){
  delAction = onConfirm;
  document.getElementById('delTitle').textContent = title || 'Delete item?';
  document.getElementById('delMessage').textContent = message || 'This cannot be undone.';
  resetDeleteHold();
  showModal('deleteOverlay','delKeepBtn');
}
function cancelDeleteModal(){
  if(delHolding) return;
  closeModal('deleteOverlay');
  delAction = null;
}
function resetDeleteHold(){
  clearTimeout(delTimer); delTimer = null; delHolding = false;
  const btn = document.getElementById('delHoldBtn');
  if(btn) btn.classList.remove('holding');
  const lbl = document.getElementById('delLabel');
  if(lbl) lbl.textContent = 'Delete';
  const keep = document.getElementById('delKeepBtn');
  const close = document.getElementById('delCloseBtn');
  if(keep) keep.disabled = false;
  if(close) close.disabled = false;
}
function startDeleteHold(e){
  if(e && e.pointerType && e.button !== 0) return;
  if(e && e.type === 'keydown' && e.repeat) return;
  if(delHolding || !delAction) return;
  if(e && e.preventDefault) e.preventDefault();
  delHolding = true;
  const btn = document.getElementById('delHoldBtn');
  const keep = document.getElementById('delKeepBtn');
  const close = document.getElementById('delCloseBtn');
  if(keep) keep.disabled = true;
  if(close) close.disabled = true;
  document.getElementById('delLabel').textContent = 'Deleting';
  void btn.offsetWidth; /* restart left-to-right fill from 0 */
  btn.classList.add('holding');
  delTimer = setTimeout(finishDeleteHold, HOLD_MS);
}
function stopDeleteHold(){
  if(!delHolding) return;
  resetDeleteHold();
}
function deleteHoldKey(e){
  if(e.key === ' ' || e.key === 'Enter') startDeleteHold(e);
}
function finishDeleteHold(){
  const fn = delAction;
  delAction = null;
  resetDeleteHold();
  closeModal('deleteOverlay');
  if(fn) fn();
}

let lastFocus = null;
function showModal(id, focusId){
  const ov = document.getElementById(id);
  if(!ov) return;
  lastFocus = document.activeElement;
  ov.classList.add('show');
  document.body.style.overflow='hidden';
  void ov.offsetHeight; /* force layout so display:flex applies before focusing */
  function focusIt(){
    // Prefer an explicit target, then the first real form field, never the close button.
    let first = focusId ? document.getElementById(focusId) : null;
    if(!first) first = ov.querySelector('input:not([type=color]):not([disabled]),textarea:not([disabled]),select:not([disabled])')
              || ov.querySelector('button:not([disabled])');
    if(first){ try{ first.focus({preventScroll:true}); if(first.tagName==='INPUT' && first.select) first.select(); }catch(e){ first.focus(); } }
  }
  focusIt();
  requestAnimationFrame(focusIt);
  setTimeout(focusIt, 0);
}
function closeModal(id){
  const ov = document.getElementById(id);
  if(ov) ov.classList.remove('show');
  if(!document.querySelector('.overlay.show')) document.body.style.overflow='';
  if(lastFocus && document.body.contains(lastFocus)){ try{ lastFocus.focus(); }catch(e){} }
  lastFocus=null;
}
/* Escape closes the topmost modal; Tab stays trapped inside it (WCAG 2.1 AA). */
document.addEventListener('keydown', function(e){
  const open = [...document.querySelectorAll('.overlay.show')];
  if(!open.length) return;
  const ov = open[open.length-1];
  if(e.key==='Escape'){ e.preventDefault(); if(delHolding){ stopDeleteHold(); return; } closeModal(ov.id); return; }
  if(e.key!=='Tab') return;
  const f = [...ov.querySelectorAll('button,input,select,textarea,[tabindex]:not([tabindex="-1"])')].filter(el=>!el.disabled && el.offsetParent!==null);
  if(!f.length) return;
  const first=f[0], last=f[f.length-1];
  if(e.shiftKey && document.activeElement===first){ e.preventDefault(); last.focus(); }
  else if(!e.shiftKey && document.activeElement===last){ e.preventDefault(); first.focus(); }
});
/* ---------- new client wizard ---------- */
let ncTemplate = null;
function escHtml(s){ return esc(s); }
function toggleNcEditor(id){
  const el = document.getElementById(id);
  if(el) el.hidden = !el.hidden;
}
async function openNewClientWizard(){
  const err = document.getElementById('ncError');
  err.hidden = true; err.textContent = '';
  document.getElementById('ncName').value = '';
  document.getElementById('ncFiles').innerHTML = '<div class="nc-hint">Loading starter files…</div>';
  try{
    const res = await fetch('/api/client-template');
    ncTemplate = await res.json();
  }catch(e){ ncTemplate = {files:[], agent_default:''}; }
  const rows = (ncTemplate.files||[]).map((f,i)=>{
    const key = 'ncEdit_'+i;
    const note = f.secret
      ? '<span class="nc-sub">copied from starter, content hidden</span>'
      : '<button type="button" class="nc-edit-btn" onclick="event.preventDefault();toggleNcEditor(\''+key+'\')">Edit content</button>';
    const editor = f.secret ? '' : '<div class="nc-editor" id="'+key+'" hidden><textarea rows="4" spellcheck="false" data-nc-content="'+esc(f.name)+'">'+escHtml(f.content||'')+'</textarea></div>';
    return '<div><label class="nc-item"><input type="checkbox" data-nc-file="'+esc(f.name)+'" checked><span>'+esc(f.name)+' '+note+'</span></label>'+editor+'</div>';
  }).join('');
  document.getElementById('ncFiles').innerHTML = rows || '<div class="nc-hint">No starter files found.</div>';
  document.getElementById('ncAgentContent').value = ncTemplate.agent_default || '';
  document.getElementById('ncAgentBox').hidden = true;
  showModal('newClientOverlay','ncName');
}
async function submitNewClient(){
  const err = document.getElementById('ncError');
  const btn = document.getElementById('ncSubmit');
  const name = document.getElementById('ncName').value.trim();
  if(!name){ err.hidden=false; err.textContent='Enter a client name.'; return; }
  const files = {};
  document.querySelectorAll('[data-nc-file]').forEach(cb=>{
    const fname = cb.dataset.ncFile;
    const ta = document.querySelector('[data-nc-content="'+CSS.escape(fname)+'"]');
    files[fname] = {include: cb.checked, content: ta ? ta.value : undefined};
  });
  const payload = {
    name: name, files: files,
    agent: document.getElementById('ncAgent').checked,
    agent_content: document.getElementById('ncAgentContent').value,
    git: document.getElementById('ncGit').checked,
    auth: document.getElementById('ncAuth').checked,
  };
  btn.disabled = true; btn.textContent = 'Creating…';
  err.hidden = true;
  try{
    const res = await fetch('/api/client-create',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(payload)});
    const out = await res.json();
    if(out.error){ err.hidden=false; err.textContent=out.error; return; }
    closeModal('newClientOverlay');
    fetchState();
    let msg = 'Client "'+out.slug+'" created';
    if(out.auth_started) msg += ' · terminal opened for hs account auth';
    else if(payload.auth) msg += ' · no terminal emulator found; run hs account auth manually';
    toast(msg);
  }catch(e){ err.hidden=false; err.textContent='Could not create client: '+e.message; }
  finally{ btn.disabled=false; btn.textContent='Create Client'; }
}
function openAddTask(prefer,due){
  const sel=document.getElementById('aClient');
  const names=clientNames();
  sel.innerHTML=names.map(n=>`<option value="${esc(n)}">${esc(n)}</option>`).join('');
  const chosen=(prefer && names.includes(prefer)) ? prefer
              : (activeClient!=='all' && names.includes(activeClient)) ? activeClient
              : (names[0]||'hubbase');
  sel.value=chosen;
  document.getElementById('aTitle').value=''; document.getElementById('aDue').value=due||'';
  document.getElementById('aPriority').value='normal';
  document.getElementById('aStatus').value='queue';
  document.getElementById('aClientNote').textContent = chosen ? ('Adding to: '+chosen) : 'Select a client';
  showModal('addOverlay','aTitle');
  const titleEl = document.getElementById('aTitle');
  if(titleEl){ titleEl.focus(); titleEl.select(); }
}
function quickAdd(status,prefer,due){ openAddTask(prefer,due); document.getElementById('aStatus').value=status; }
async function submitAdd(){
  const title=document.getElementById('aTitle').value.trim();
  const client=document.getElementById('aClient').value;
  if(!title){ showNotice('Enter a title'); return; }
  if(!client){ showNotice('Select a client'); return; }
  const status=document.getElementById('aStatus').value;
  let blocker=null;
  if(status==='blocked'){ blocker=await hubPrompt('Blocker reason:','Waiting on approval'); if(blocker===null) return; }
  const payload={title,client,priority:document.getElementById('aPriority').value,status,due:document.getElementById('aDue').value||undefined,blocker};
  await fetch('/api/task-add',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(payload)});
  closeModal('addOverlay'); toast('Task added to '+client);
  await fetchState();
  if(activeClient!=='all' && activeClient!==client) setActiveClient(client);
}
function toast(msg){
  const el=document.getElementById('toast'); el.textContent=msg; el.classList.add('show');
  clearTimeout(el._t); el._t=setTimeout(()=>el.classList.remove('show'),2200);
}

/* ---------- view switching ---------- */
function setView(v){
  currentView=v;
  document.querySelectorAll('.view-tab,.nav-item[data-view]').forEach(b=>b.classList.toggle('active',b.dataset.view===v));
  const board=document.getElementById('boardWrap'), list=document.getElementById('listWrap'),
        ph=document.getElementById('placeholder'), cal=document.getElementById('calWrap'),
        gantt=document.getElementById('ganttWrap'), table=document.getElementById('tableWrap');
  board.style.display=v==='board'?'block':'none';
  list.style.display=v==='list'?'block':'none';
  cal.style.display=v==='calendar'?'block':'none';
  gantt.style.display=v==='gantt'?'block':'none';
  table.style.display=v==='table'?'block':'none';
  const hasDataView=['board','list','calendar','gantt','table'].includes(v);
  ph.style.display=hasDataView?'none':'flex';
  updateTitle();
  if(v==='daily'){ document.getElementById('checkPanel').scrollIntoView({behavior:'smooth',block:'center'}); }
  renderAll();
}
document.querySelectorAll('.view-tab,.nav-item[data-view]').forEach(b=>b.onclick=()=>setView(b.dataset.view));
document.getElementById('clientsToggle').onclick=()=>{
  const sub=document.getElementById('clientsSubnav'), ch=document.getElementById('clientsChevron');
  sub.style.display=sub.style.display==='none'?'block':'none'; ch.classList.toggle('open');
};
document.getElementById('current-date').textContent=new Date().toLocaleDateString('en-US',{weekday:'short',month:'short',day:'numeric'});
fetchState();
</script>
</body>
</html>
"""


# ---------------------------------------------------------------- new client wizard
WORKSPACE = hub.WORKSPACE
TEMPLATE_DIR = os.path.join(WORKSPACE, "_templates", "client-starter")
SECRET_FILES = {"hubspot.config.yml"}
STAMP_MAP = [
    ("[Replace with Client Name]", "slug"),
    ("[Client Name]", "slug"),
    ("[slug]", "slug"),
    ("[YYYY-MM-DD]", "today"),
]


def sanitize_slug(raw):
    s = re.sub(r"[^a-z0-9-]+", "-", str(raw or "").strip().lower()).strip("-")
    while "--" in s:
        s = s.replace("--", "-")
    return s


def default_agent_text(slug):
    return """---
description: Dedicated HubSpot sub-agent strictly locked to clients/%s
mode: subagent
permissions:
  - action: read
    resource: clients/%s/**/*
    effect: allow
  - action: edit
    resource: clients/%s/**/*
    effect: allow
---
You are the dedicated HubSpot developer and project sub-agent for **%s**.
- **Strict Directory Boundary:** You may ONLY read, edit, or run commands inside `clients/%s/`. Never access `clients/<other-client>/` or workspace root files.
- **Status & Context:** When asked for status, report ONLY on `clients/%s/`, and keep `clients/%s/CLIENT_STATUS.md` updated in plain English.
- **HubSpot CLI:** Always run `hs` commands inside `clients/%s/` (e.g., `cd clients/%s && hs project upload`). Never read or print `hubspot.config.yml`.
- **No Unapproved Publishing:** Never upload or deploy without explicit approval.
""" % ((slug,) * 9)


def client_template_info():
    """Return template file metadata. Secret files are never read or exposed."""
    files = []
    if os.path.isdir(TEMPLATE_DIR):
        for name in sorted(os.listdir(TEMPLATE_DIR)):
            p = os.path.join(TEMPLATE_DIR, name)
            if not os.path.isfile(p) or name.startswith(".env"):
                continue
            secret = name in SECRET_FILES
            item = {"name": name, "secret": secret, "size": os.path.getsize(p)}
            if not secret:
                try:
                    with open(p, "r", encoding="utf-8", errors="replace") as f:
                        item["content"] = f.read()
                except Exception:
                    item["content"] = ""
            files.append(item)
    return {"files": files, "agent_default": default_agent_text("client-slug")}


def launch_terminal_auth(client_dir):
    """Open a real terminal window in client_dir and run `hs account auth`."""
    cmd = "cd %s && echo '=== hs account auth ===' && hs account auth; exec bash" % shlex.quote(client_dir)
    candidates = [
        ["x-terminal-emulator", "-e", "bash", "-lc", cmd],
        ["gnome-terminal", "--", "bash", "-lc", cmd],
        ["xfce4-terminal", "-e", "bash -lc " + shlex.quote(cmd)],
        ["xterm", "-e", "bash", "-lc", cmd],
        ["konsole", "-e", "bash", "-lc", cmd],
    ]
    env = os.environ.copy()
    env.setdefault("DISPLAY", ":0")
    for argv in candidates:
        if shutil.which(argv[0]):
            try:
                subprocess.Popen(
                    argv, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL, start_new_session=True, env=env,
                )
                return True
            except Exception:
                continue
    return False


def create_client_from_wizard(payload):
    slug = sanitize_slug(payload.get("name"))
    if not slug:
        return {"error": "Enter a valid client name (letters, numbers, hyphens)."}
    client_dir = os.path.join(WORKSPACE, "clients", slug)
    if os.path.exists(client_dir):
        return {"error": "Client '%s' already exists." % slug}
    if not os.path.isdir(TEMPLATE_DIR):
        return {"error": "Starter template folder is missing."}

    file_specs = payload.get("files") if isinstance(payload.get("files"), dict) else {}
    today = datetime.date.today().isoformat()
    created = []

    def stamp(text):
        for token, val in STAMP_MAP:
            text = text.replace(token, slug if val == "slug" else today)
        return text

    os.makedirs(client_dir, exist_ok=True)
    for name in sorted(os.listdir(TEMPLATE_DIR)):
        src = os.path.join(TEMPLATE_DIR, name)
        if not os.path.isfile(src) or name.startswith(".env"):
            continue
        spec = file_specs.get(name, {})
        if isinstance(spec, dict) and spec.get("include") is False:
            continue
        dst = os.path.join(client_dir, name)
        if name in SECRET_FILES:
            # Copy raw credential template without ever reading or printing its content.
            shutil.copyfile(src, dst)
            os.chmod(dst, 0o600)
        else:
            content = spec.get("content") if isinstance(spec, dict) else None
            if not isinstance(content, str):
                with open(src, "r", encoding="utf-8", errors="replace") as f:
                    content = f.read()
            if name in ("AGENTS.md", "CLIENT_STATUS.md"):
                content = stamp(content)
            with open(dst, "w", encoding="utf-8") as f:
                f.write(content)
        created.append(name)

    agent_created = False
    if payload.get("agent", True):
        agent_dir = os.path.join(WORKSPACE, ".opencode", "agents")
        os.makedirs(agent_dir, exist_ok=True)
        agent_content = payload.get("agent_content")
        if not isinstance(agent_content, str) or not agent_content.strip():
            agent_content = default_agent_text(slug)
        with open(os.path.join(agent_dir, slug + ".md"), "w", encoding="utf-8") as f:
            f.write(agent_content)
        agent_created = True

    git_created = False
    if payload.get("git", True):
        subprocess.run(["git", "-C", client_dir, "init", "-q"], check=False)
        subprocess.run(["git", "-C", client_dir, "add", "-A"], check=False)
        subprocess.run(
            ["git", "-C", client_dir, "-c", "user.name=hs-architect",
             "-c", "user.email=hs-architect@localhost", "commit", "-q",
             "-m", "chore: initial %s snapshot" % slug],
            check=False,
        )
        git_created = True

    auth_started = False
    if payload.get("auth"):
        auth_started = launch_terminal_auth(client_dir)

    try:
        hub.sync_tracker()
    except Exception:
        pass
    return {
        "status": "ok", "slug": slug, "created": created,
        "agent": agent_created, "git": git_created, "auth_started": auth_started,
    }


class DashboardHandler(http.server.BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        pass  # keep terminal clean

    def send_json(self, data, code=200):
        body = json.dumps(data).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def read_payload(self):
        try:
            length = int(self.headers.get("Content-Length", 0))
            return json.loads(self.rfile.read(length).decode("utf-8") or "{}")
        except Exception:
            return {}

    def do_GET(self):
        path = urllib.parse.urlparse(self.path).path
        if path in ("/", "/index.html"):
            body = HTML_TEMPLATE.encode("utf-8")
            self.send_response(200)
            self.send_header("Content-Type", "text/html; charset=utf-8")
            self.send_header("Cache-Control", "no-store, must-revalidate")
            self.send_header("Content-Length", str(len(body)))
            self.end_headers()
            self.wfile.write(body)
        elif path == "/api/state":
            self.send_json({
                "checklist": hub.load_checklist_state(),
                "routine": hub.load_routine(),
                "tasks": hub.load_tasks(),
                "clients": hub.clients_status(),
            })
        elif path == "/api/client-template":
            self.send_json(client_template_info())
        else:
            self.send_json({"error": "not found"}, 404)

    def do_POST(self):
        path = urllib.parse.urlparse(self.path).path
        payload = self.read_payload()
        if path == "/api/check":
            num, done = payload.get("num"), payload.get("done", True)
            if num:
                hub.check_item(int(num), bool(done))
            self.send_json({"status": "ok"})
        elif path == "/api/task-add":
            title = payload.get("title")
            if title:
                hub.task_add(title, payload.get("client", "hubbase"),
                             payload.get("status", "queue"),
                             payload.get("priority", "normal"),
                             payload.get("due") or hub.today_str(),
                             payload.get("blocker"))
            self.send_json({"status": "ok"})
        elif path == "/api/task-move":
            tid, status = payload.get("task_id"), payload.get("status")
            if tid and status:
                hub.task_move(tid, status, payload.get("blocker"))
            self.send_json({"status": "ok"})
        elif path == "/api/task-update":
            tid = payload.get("task_id")
            tasks = hub.load_tasks()
            for t in tasks:
                if t["id"] == tid:
                    for key in ("title", "notes", "blocker", "status", "due", "priority"):
                        if key in payload:
                            t[key] = payload[key]
                    hub.save_tasks(tasks)
                    hub.sync_tracker()
                    break
            self.send_json({"status": "ok"})
        elif path == "/api/task-delete":
            tid = payload.get("task_id")
            deleted = hub.task_delete(tid) if tid else False
            self.send_json({"status": "ok" if deleted else "not-found"})
        elif path == "/api/task-reorder":
            tid = payload.get("task_id")
            moved = hub.task_reorder(tid, payload.get("before_id"), payload.get("status"), payload.get("blocker")) if tid else False
            self.send_json({"status": "ok" if moved else "not-found"})
        elif path == "/api/client-create":
            result = create_client_from_wizard(payload)
            self.send_json(result, 400 if "error" in result else 200)
        elif path == "/api/run-action":
            action = payload.get("action")
            if action == "daily":
                hub.generate_daily_log()
            elif action == "sync":
                hub.sync_tracker()
            self.send_json({"status": "ok"})
        else:
            self.send_json({"error": "not found"}, 404)


def run():
    server = http.server.ThreadingHTTPServer(("127.0.0.1", PORT), DashboardHandler)
    print("HubSpot Workspace dashboard: http://127.0.0.1:%d" % PORT, flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass


if __name__ == "__main__":
    run()
