"""Handover 1.5 — run with Python 3.9+ using a local SQLite database."""
import getpass
import gzip
import json
import os
from pathlib import Path
import secrets
import sqlite3
import sys
import threading
from contextlib import closing
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import webbrowser

ROOT = Path(__file__).resolve().parent
DB = ROOT / "handover.db"
TOKEN = secrets.token_urlsafe(28)
USER = (os.environ.get("USERNAME") or getpass.getuser()).upper()
SCHEMA = """
CREATE TABLE audit(id INTEGER PRIMARY KEY, event_time TEXT DEFAULT (datetime('now','+7 hours')), username TEXT, result TEXT, activity TEXT);
CREATE TABLE metadata (revision INTEGER NOT NULL);
INSERT INTO metadata VALUES(0);
CREATE TABLE materials (sap TEXT PRIMARY KEY, name TEXT, mpn TEXT, unit TEXT);
CREATE TABLE receivers (name TEXT PRIMARY KEY, location TEXT, cost_center TEXT);
CREATE TABLE departments (dept TEXT PRIMARY KEY, cost_center TEXT);
CREATE TABLE descriptions (sap TEXT, vietnamese TEXT, PRIMARY KEY(sap,vietnamese));
CREATE TABLE updates (category TEXT PRIMARY KEY, content TEXT);
CREATE TABLE transactions (
 tab TEXT NOT NULL, position INTEGER NOT NULL, week TEXT, day TEXT, shift INTEGER,
 sap TEXT, name TEXT, mpn TEXT, qty NUMERIC, unit TEXT, net_price NUMERIC,
 receiver TEXT, bm_no TEXT, location TEXT, cost_center TEXT, delivery_by TEXT,
 amount NUMERIC, remark TEXT, PRIMARY KEY(tab,position));
CREATE INDEX week_idx ON transactions(tab,week);
"""
CATEGORIES = {"material":2,"receivers":3,"individual":2,"department":2,"vietnamese":2}
class Conflict(Exception):
    pass

def connect():
    return sqlite3.connect(DB.as_uri()+"?mode=rw", uri=True,timeout=10)

def snapshot():
    with closing(connect()) as db:
        db.execute("BEGIN")
        data = {k:json.loads(v) for k,v in db.execute("SELECT * FROM updates")}
        data.update(rev=db.execute("SELECT revision FROM metadata").fetchone()[0],op=[],wh=[])
        for row in db.execute("SELECT * FROM transactions ORDER BY tab,position"):
            tab,_,*r=row
            data[tab].append(r if tab=="op" else r[:8]+[r[i] for i in (9,15,13,11,12)])
        seed = [[[s,[n,m,u]] for s,n,m,u in db.execute("SELECT * FROM materials")],
                list(db.execute("SELECT * FROM receivers")),list(db.execute("SELECT * FROM departments"))]
        vn={}
        for sap,v in db.execute("SELECT * FROM descriptions ORDER BY rowid"):
            vn.setdefault(sap,[]).append(v)
        config = ROOT / "operators.json"
        operators = json.loads(config.read_text(encoding="utf-8-sig")) if config.is_file() else []
        return dict(user=USER,seed=seed,translations=list(vn.items()),data=data,operators=operators)

def record(db,status,activity):
    db.execute('INSERT INTO audit(username,result,activity) VALUES(?,?,?)',(USER,str(status)[:40],str(activity)[:600]))

def apply(rev,change,activity="Lưu"):

    if not isinstance(change,dict) or not change:
        raise ValueError
    with closing(connect()) as db, db:
        db.execute("BEGIN IMMEDIATE")
        if db.execute("SELECT revision FROM metadata").fetchone()[0]!=rev:
            raise Conflict
        for k,rows in change.items():
            if k=="settings" and isinstance(rows,dict):
                db.execute("INSERT OR REPLACE INTO updates VALUES(?,?)",(k,json.dumps(rows,ensure_ascii=False)))
                continue
            if rows is not None and not isinstance(rows,list):
                raise ValueError
            if k in ("op","wh"):
                db.execute("DELETE FROM transactions WHERE tab=?",(k,))
                for i,r in enumerate(rows or []):
                    if not isinstance(r,list) or len(r)!=(16 if k=="op" else 13):
                        raise ValueError
                    if k=="wh":
                        r=r[:8]+["",r[8],"",r[11],r[12],r[10],"",r[9]]
                    db.execute("INSERT INTO transactions VALUES("+",".join(["?"]*18)+")",[k,i]+r)
            elif k in CATEGORIES:
                if any(not isinstance(row,list) or len(row)!=CATEGORIES[k] for row in rows or []):
                    raise ValueError
                db.execute("INSERT OR REPLACE INTO updates VALUES(?,?)",(k,json.dumps(rows,ensure_ascii=False)))
            else:
                raise ValueError
        record(db,"Thành công",activity)
        db.execute("UPDATE metadata SET revision=revision+1")
        return rev+1

class Handler(BaseHTTPRequestHandler):
    def log_message(self,*args):
        pass
    def respond(self,status,body,kind="application/json"):
        raw=body if isinstance(body,bytes) else json.dumps(body,ensure_ascii=False).encode()
        self.send_response(status)
        self.send_header("Content-Type",kind+"; charset=utf-8")
        if len(raw)>5000 and 'gzip' in self.headers.get('Accept-Encoding',''):
            raw=gzip.compress(raw,compresslevel=1)
            self.send_header("Content-Encoding","gzip")
        self.send_header("Cache-Control","no-store")
        self.send_header("Referrer-Policy","no-referrer")
        self.send_header("X-Frame-Options","DENY")
        self.send_header("Content-Security-Policy","default-src 'none'; img-src data:; script-src 'unsafe-inline'; style-src 'unsafe-inline'; connect-src 'self'; base-uri 'none'; form-action 'none'")
        self.send_header("Content-Length",str(len(raw)))
        self.end_headers()
        self.wfile.write(raw)
    def valid(self):
        return self.headers.get('Host')==self.server.host and self.headers.get('X-Handover')==TOKEN
    def do_GET(self):
        if self.headers.get('Host')==self.server.host and self.path=='/'+TOKEN+'/':
            self.respond(200,HTML.encode(),'text/html')
        elif self.path=='/'+TOKEN+'/Database-Mau.xlsx':
            self.respond(200,TEMPLATE,'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
        elif self.valid() and self.path in ('/logs','/logs?all=1'):
            with closing(connect()) as db:
                self.respond(200,db.execute("SELECT event_time,username,result,activity FROM audit ORDER BY id DESC"+(" LIMIT 200" if self.path=="/logs" else "")).fetchall())
        elif self.valid() and self.path=='/data':
            self.respond(200,snapshot())
        else:
            self.respond(404,{})
    def do_POST(self):
        if not self.valid() or self.headers.get('Origin')!='http://'+self.server.host or self.path not in ("/save","/log"):
            return self.respond(403,{})
        try:
            n=int(self.headers.get('Content-Length','0'))
            if not 0<n<=100*1024*1024:
                raise ValueError
            payload=json.loads(self.rfile.read(n))
            if self.path=='/log':
                with closing(connect()) as db,db:
                    record(db,payload["status"],payload["message"])
                return self.respond(200,{})
            revision=apply(payload['rev'],payload['change'],payload.get('activity','Lưu'))
        except Conflict:
            return self.respond(409,{"error":"Dữ liệu đã đổi ở cửa sổ khác. Tải lại trang trước khi lưu."})
        except (ValueError,TypeError,KeyError,OverflowError,sqlite3.Error):
            return self.respond(400,{"error":"Không lưu được. Kiểm tra dữ liệu, dung lượng và quyền ghi handover.db."})
        self.respond(200,{"rev":revision})

def initialize():
    if not DB.exists():
        with closing(sqlite3.connect(DB)) as db:
            db.executescript("BEGIN IMMEDIATE;"+SCHEMA+"COMMIT;")

def start():
    initialize()
    with closing(connect()) as db:
        db.execute("SELECT revision FROM metadata").fetchone()
    with ThreadingHTTPServer(('127.0.0.1',0),Handler) as server:
        server.host='127.0.0.1:'+str(server.server_port)
        url='http://'+server.host+'/'+TOKEN+'/'
        print('Handover 1.5 - Ctrl+C to stop.\n'+url,flush=True)
        threading.Timer(0.25,webbrowser.open,args=(url,)).start()
        try:
            server.serve_forever()
        except KeyboardInterrupt:
            pass

import base64
TEMPLATE=base64.b64decode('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')
HTML=r"""<!DOCTYPE html><html lang="vi"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Handover · Optimain Transfer & WH</title>
<style>
*{box-sizing:border-box}body{margin:0;background:#f3f6f8;color:#172e40;font:14px Arial,sans-serif;--green:#12634e}header,.flex,button,nav,.step,footer{display:flex;align-items:center;gap:10px}header{background:#102b3c;color:white;height:68px;padding:0 3.3%;gap:15px}header strong{font-size:21px;letter-spacing:-.6px}header small{color:#ccdae2}svg{width:18px;height:18px;flex:none;vertical-align:middle}header>svg{color:#b3ec79;width:33px;height:33px}main{width:93.4%;max-width:1720px;margin:28px auto}.push{margin-left:auto}button,input,select{font:inherit;border:1px solid #ced8df;background:white;color:inherit;border-radius:7px;height:40px;padding:0 12px;min-width:0}button{font-weight:600;cursor:pointer;justify-content:center;white-space:nowrap}button:hover{filter:brightness(.95)}.primary{background:var(--green);color:white;border:0;padding:0 19px}header button{background:#203f50;border-color:#456270}h1{margin:0;font-size:28px;letter-spacing:-.85px}h2{font-size:17px;margin:0;letter-spacing:-.25px}small,footer,p{color:#607486;font-size:13px;line-height:1.55}.badge,.qty{font-size:12px;border-radius:6px;padding:5px 9px;background:#e2f3e9;color:#12634e;font-weight:600}.badge{color:#d5ebfb;background:#294858}section,dialog{background:white;border:1px solid #dce4e8;border-radius:14px;box-shadow:0 2px 4px #18314906;overflow:hidden}section{margin-top:21px}nav{padding:17px 22px;flex-wrap:wrap}nav>svg,h2 svg{color:var(--green);width:21px;height:21px}.meta{font-size:13px;color:#506779;gap:8px}.meta b{color:#173348}.meta i{height:16px;width:1px;background:#d5dfe4;margin:0 9px}.grid{display:grid;grid-template-columns:repeat(12,1fr);gap:18px 16px;padding:20px 22px;border-top:1px solid #e4ebef}label{grid-column:span 2;font-weight:600;font-size:13px;display:block}input,select,.step{display:block;width:100%;margin-top:8px;font-weight:400;font-size:14px;height:41px}input:focus,select:focus{outline:2px solid #87c9ae;border-color:#187d5b}input:read-only{background:#f2f6f8;color:#485e70;border-color:#e1e8ec}label small{float:right;font-size:11px;color:var(--green)}.step{display:flex;gap:0;border:1px solid #ced8df;border-radius:7px}.step button,.step input{border:none;background:transparent;margin:0;text-align:center}.step button{font-size:20px;color:#31596a}.step input{padding:0;appearance:textfield}.step input::-webkit-inner-spin-button{display:none}.actions{padding:13px 22px;background:#f9fbfc;border-top:1px solid #e4ebef}.plain{border:0;background:none;color:#465e70}.scroll{overflow:auto;max-height:420px}table{width:100%;border-collapse:separate;border-spacing:0;white-space:nowrap;font-size:13px;text-align:left}th,td{padding:0 10px;height:42px;border-bottom:1px solid #e6ecef}th{background:#92d050;color:#142e1b;position:sticky;top:0;border-right:1px solid #84bd49;height:39px}td{max-width:200px;overflow:hidden;text-overflow:ellipsis}td:nth-child(4){font-weight:bold;color:#136852}td:nth-child(3),td:nth-child(7){text-align:center}td:nth-child(7){font-weight:bold}tbody tr:hover{background:#f1f9f4}footer{padding:12px 21px}nav input,nav select{margin:0;width:auto;height:36px;font-size:13px}nav input{width:245px}.circle{border-radius:50%;background:#d9f4bd;color:#1c492a;font-weight:bold;display:grid;place-items:center;width:34px;height:34px}dialog{padding:24px;width:455px;color:inherit;box-shadow:0 16px 55px #102b3c33}dialog::backdrop{background:#112a3f66}dialog label{margin:18px 0}dialog .line{padding:13px 0;border-bottom:1px solid #e3eaee}dialog .actions{margin:20px -24px -24px}dialog input[type=file]{padding:9px}#toast{position:fixed;bottom:20px;left:50%;transform:translateX(-50%);background:#123747;color:white;padding:14px 22px;border-radius:8px}#toast:empty{display:none}.sap{position:relative}.sap svg{position:absolute;right:12px;bottom:12px;color:var(--green)}.sap input{border-color:#348565;padding-right:34px;font-weight:bold}.sap input::-webkit-calendar-picker-indicator{opacity:0}#user{font-size:13px}.wide{grid-column:span 3}.big{grid-column:span 4}.one{grid-column:span 1}#status{font-size:12px}
@media(max-width:1080px){.grid{grid-template-columns:repeat(6,1fr)}.grid label{grid-column:span 2}.meta,.actions,.top{flex-wrap:wrap}.one{min-width:0}header small{display:none}}@media(max-width:710px){.grid{grid-template-columns:1fr 1fr;padding:15px}.grid label{grid-column:span 1}.grid .big,.grid .sap{grid-column:span 2}header{gap:7px}header .badge,header>svg,.circle,.meta i{display:none}header strong{font-size:17px}h1{font-size:23px;width:100%}.push{margin-left:0}header .push{margin-left:auto}nav{padding:14px}.meta{width:100%}nav input{width:100%}.actions{padding:12px}.step button{padding:0 9px}}
.wh th{background:#92d050}.wh #note:read-only{background:#e6f6de}.top button[id]{font-size:18px;min-width:100px} [hidden]{display:none!important}dialog{max-height:90vh;overflow:auto}#toast{z-index:100}input:read-only#note{background:#e8f6dd}button:disabled{opacity:.5}#feedback{overflow-wrap:anywhere} @media(max-width:900px){.top{flex-wrap:wrap}} dialog:has(#mapping){width:min(940px,96vw)}.pair{display:grid;grid-template-columns:repeat(auto-fit,minmax(235px,1fr));gap:16px}.pair label{grid-column:auto;margin:0}#reviewBM td{max-width:none}#reviewBM td:nth-child(4){color:#12634e}#reviewBM td:nth-child(7){text-align:left;font-weight:400;color:#915005}#mapping label{margin:10px 0}#mapping p{margin:8px 0}body.wh #bmAction{display:none}.top{flex-wrap:wrap}#prefs .panel{padding:18px 22px;border-top:1px solid #e5ebef}#prefs .pair{display:grid;grid-template-columns:repeat(auto-fit,minmax(230px,1fr));gap:18px}#prefs a{color:#12634e;font-weight:bold}progress{flex:1;width:120px;accent-color:#12634e;height:16px}.operator{margin:13px 0;align-items:end}.operator label{flex:1}.operator input[type=color]{padding:3px;cursor:pointer}#events td{max-width:none;text-align:left;font-weight:normal;white-space:normal}#events td:last-child{min-width:250px}#settingsBtn{font-size:15px}.scroll th{background:#92d050}tbody tr:hover td{background:#ffffff33}.top{gap:8px}#prefs input[type=file]{padding:9px}#pct{min-width:46px}#feedback{color:#12634e;font-weight:600}dialog:has(.auditBox){width:min(970px,96vw)}.auditBox{background:#f7faf9;border:1px solid #c6ded5;border-radius:10px;padding:14px;margin:12px 0;overflow-wrap:anywhere}.auditBox>.flex{flex-wrap:wrap}.auditFile{background:white;padding:12px;border-radius:7px;margin:10px 0;border:1px solid #e0e6e3}.auditBox p{margin:6px 0}.auditBox .scroll{margin-top:10px}.auditBox td:nth-child(7),#reviewBM .auditBox td:nth-child(7){color:#a44110;text-align:left;max-width:none}.auditBox td:nth-child(6){font-weight:bold}.auditBox th,.auditBox td{height:34px}#reviewBM{scroll-margin:12px}#shiftNow{display:flex;align-items:center;gap:9px;color:#d9f4bd;border-left:1px solid #476173;padding-left:16px;font-size:15px;white-space:nowrap}#shiftNow span{font-size:13px;color:#eef6fc}#shiftNow b{font-weight:700}@media(max-width:740px){#shiftNow span,#shiftNow svg{display:none}#shiftNow{font-size:13px;padding-left:8px}header{flex-wrap:wrap;height:auto;min-height:66px;padding:10px}header button{max-width:44vw;overflow:hidden}} :root{--ease:cubic-bezier(.2,.75,.22,1);--edge:#d9e3e6;--ink:#123142;--muted:#506876;--focus:#008261}
body{--green:#026849;font-family:"Segoe UI",system-ui,sans-serif;color:var(--ink);background:radial-gradient(ellipse at 80% 0,#d8f2e9aa,transparent 49%),#eff4f6;min-height:100vh;font-variant-numeric:tabular-nums}
header{height:74px;padding-inline:max(3%,(100vw - 1720px)/2);position:relative;background:linear-gradient(108deg,#092333,#113747 56%,#0b3840);box-shadow:0 2px 8px #0a2c3917;gap:12px}
header strong{font-size:23px;letter-spacing:-.85px}header small{color:#c3d6dc}header .circle{color:#004637;background:linear-gradient(150deg,#daffcf,#83e7bb);box-shadow:inset 0 1px 2px #fff9,0 2px 8px #001c2766}
header>svg{color:#a4f2bc;width:34px;height:34px}
header #user{background:#ffffff0c;border-color:#ffffff38;box-shadow:none}
#shiftNow{padding:10px 15px;border:1px solid #98f3cc38;background:#6deaac15;border-radius:12px;color:#bcffce;margin-left:6px}#shiftNow span{color:#d9f4ed}
main{width:94%;margin:22px auto 32px}
button,input,select,.step{border-radius:10px;border-color:#cad9df;transition:border-color .17s,background-color .17s,box-shadow .2s,transform .22s var(--ease);font-family:inherit}
button{height:41px;box-shadow:0 2px 3px #12314208;gap:8px;line-height:1.15;padding:0 15px}
button:hover{filter:none}button:enabled:hover{transform:translateY(-1.5px);box-shadow:0 4px 11px #122d3915;border-color:#72a59a}
button:enabled:active{transform:translateY(1px) scale(.985);box-shadow:inset 0 2px 5px #001b191a}
button.plain,.step button{box-shadow:none}button.plain:hover,.step button:hover{box-shadow:none;background:#e8f1f2}
button.primary{background:linear-gradient(175deg,#008564,#00664f);box-shadow:0 3px 0 #004e3d,0 6px 10px #005c4321,inset 0 1px #ffffff44}
button.primary:hover{box-shadow:0 3px 0 #004e3d,0 8px 16px #00664f28}
button.primary:active{transform:translateY(2px)}
:focus-visible{outline:3px solid #098768;outline-offset:3px}header button:focus-visible{outline-color:#baffd3}
.top{gap:10px}.top button[id]{font-size:14px;min-width:0}.rail{position:relative;display:flex;align-items:center;gap:3px;border-radius:14px;background:#dfe9ec;box-shadow:inset 0 1px 3px #102b3c14,0 1px white;padding:4px;isolation:isolate}
.rail button,.rail button.primary,.rail button:enabled:hover{box-shadow:none;background:none;border:0;transform:none;height:39px;font-size:14px!important;color:#405966;padding:0 16px;z-index:1}
.rail button.primary{color:#075c47}.rail button:not(.primary):hover{color:#003e31;background:#ffffff55}
#indicator{position:absolute;left:0;top:4px;height:39px;background:white;border:1px solid #c8dad7;border-radius:11px;box-shadow:0 2px 4px #002e3415;transition:transform .36s var(--ease),width .36s var(--ease);pointer-events:none}
section{margin-top:18px;border-radius:19px;box-shadow:0 2px 3px #14324304,0 7px 23px #133a4307;border:1px solid var(--edge)}
h2{font-size:18px;font-weight:680;letter-spacing:-.5px}
#work section:first-child nav{position:relative;isolation:isolate;min-height:84px;padding:8px 24px 8px 12px;gap:14px;background:radial-gradient(ellipse at 0 80%,#ddf7ed,transparent 53%),linear-gradient(100deg,#f3fcf8,#fff 69%)}
#work section:first-child nav:before{content:"";z-index:-1;position:absolute;inset:0 60% 0 0;background:radial-gradient(#6db9a259 .9px,transparent 1.2px) 0 0/13px 13px;mask-image:linear-gradient(90deg,black,transparent 84%)}
#titleBlock h2{font-size:21px;letter-spacing:-.68px}#titleBlock small{font-weight:650;font-size:11px;letter-spacing:1.2px;text-transform:uppercase;color:#08684e}
.meta{padding:9px 13px;background:white;border:1px solid #e1e9eb;box-shadow:0 2px 6px #17354906;border-radius:11px}.meta svg{color:#007851}
.grid{padding:19px 24px 22px;gap:17px 18px;border-color:#e0ebec}
.grid label{min-width:0;font-size:13px;letter-spacing:.03px;color:#274452}.grid label small{font-weight:550;letter-spacing:0}
input:not([type=checkbox]),select,.step{height:42px}input::placeholder{color:#657984;opacity:1}
input:read-only{background:#f1f5f7;color:#365363;border-color:#e2e9ec}.grid input:read-only{cursor:default}
input:focus,select:focus,.step:focus-within{outline:none;border-color:var(--focus);box-shadow:0 0 0 3px #00a67826}
.step input:focus{box-shadow:none}.step{overflow:hidden}.step button{background:#f3f7f8;border-radius:8px;font-size:19px;width:40px;height:100%}.step input{font-weight:650}
.sap input{letter-spacing:.3px;color:#055946}.sap input::placeholder{letter-spacing:0;font-weight:400}
#entry .actions{padding:14px 24px 16px;background:#fbfdfd}.actions small svg{color:#267565}
#work section+section nav{padding:15px 22px;gap:10px}#work section+section nav>svg{color:#06785c}
#work nav input[type=search],#work nav select{height:37px;max-width:100%}
#search{padding-left:34px;background:white url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='%23516f77' stroke-width='2'%3E%3Ccircle cx='10' cy='10' r='6'/%3E%3Cpath d='m15 15 6 6'/%3E%3C/svg%3E") no-repeat 10px center/17px}
.qty{border-radius:20px;padding:5px 11px}.scroll{scrollbar-color:#a9c4c3 #eef3f5;scrollbar-width:thin}
#historyTable{font-size:13px}#historyTable th{font-size:12.5px;height:40px;z-index:1}
#historyTable td{height:43px;border-color:#132d3f14;color:inherit}
#historyTable td:nth-child(4){font-weight:700}
#historyTable tr:hover:not(.emptyRow) td{background:#ffffff22;box-shadow:inset 0 -2px #005c4859}
#historyTable tr:hover:not(.emptyRow) td:first-child{box-shadow:inset 4px 0 #006d58,inset 0 -2px #005c4859}
#historyTable td.emptyCell{height:114px;text-align:center;background:#fbfdfd;max-width:none;color:#45616d;font-size:14px}
#historyTable .emptyCell svg{color:#388975;display:block;width:27px;height:27px;margin:0 auto 7px}
#historyTable .emptyCell small{display:block;margin-top:4px}
#work footer{padding:10px 18px 10px 22px;flex-wrap:wrap;border-top:1px solid #e7edef}
footer .plain{color:#914035;font-size:13px;height:34px}
#pager{display:flex;align-items:center;gap:8px;margin-left:auto}#pager button{height:31px;width:32px;padding:3px}#pager button:disabled{cursor:default}
#status:before{content:"";display:inline-block;width:7px;height:7px;background:#138961;box-shadow:0 0 0 3px #e4f6ee;border-radius:50%;margin:0 10px 1px 2px}
dialog{border:1px solid #fff;border-radius:19px;box-shadow:0 28px 86px #0d2c4252;max-height:90dvh}dialog::backdrop{background:#0a233960;backdrop-filter:blur(5px)}
dialog[open]{animation:enterDialog .26s var(--ease)}dialog[open]::backdrop{animation:shade .19s ease}
@keyframes enterDialog{from{opacity:0;transform:perspective(850px) translateY(10px) rotateX(-5deg) scale(.98)}to{opacity:1;transform:none}}
@keyframes shade{from{opacity:0}to{opacity:1}}
#toast:not(:empty){background:#103e38;color:#fff;max-width:92vw;border:1px solid #3e746b;border-radius:13px;box-shadow:0 8px 22px #122f4236;animation:notifyIn .3s var(--ease)}
@keyframes notifyIn{from{opacity:0;transform:translate(-50%,12px)}}
#prefs nav{background:linear-gradient(110deg,#edf9f5,white 65%)}#prefs h3{margin-top:28px}#prefs .panel{padding:21px 24px}#prefs #feedback{min-height:21px}
#prefs #events td{padding-block:9px}.operator{padding:11px 15px;border-radius:13px;background:#f6f9fa}.operator button{color:#9a4133}
#motionToggle{color:#d5f2ee;padding:0;width:36px;height:36px;flex:none;background:none;border-color:#ffffff35}
#motionToggle[aria-pressed=true]{background:#d8f7df;color:#114338}
.scene{position:relative;flex:0 0 102px;height:70px;perspective:460px}
.scene:before{content:"";position:absolute;inset:64% 13% 0;background:#0a564c47;filter:blur(6px);border-radius:50%}
.rig,.solid{position:absolute;transform-style:preserve-3d;left:50%;top:50%;width:0;height:0}
.rig{transform:translateY(4px) rotateX(var(--pitch,-27deg)) rotateY(var(--yaw,-37deg));transition:transform .45s var(--ease)}
body.wh .rig{transform:translateY(4px) rotateX(var(--pitch,-27deg)) rotateY(calc(var(--yaw,-37deg) + 90deg))}
.solid{transform:translate3d(var(--x),var(--y),var(--z))}.solid i{position:absolute;background:var(--a);border-radius:2px;box-shadow:inset 0 0 0 .6px #08373425;backface-visibility:hidden;overflow:hidden}
.solid i:nth-child(-n+2){width:var(--w);height:var(--h);top:calc(var(--h)/-2);left:calc(var(--w)/-2);transform:translateZ(calc(var(--d)/2));background:linear-gradient(130deg,#ffffff17,transparent),var(--a)}
.solid i:nth-child(2){transform:rotateY(180deg) translateZ(calc(var(--d)/2))}
.solid i:nth-child(3),.solid i:nth-child(4){height:var(--h);width:var(--d);top:calc(var(--h)/-2);left:calc(var(--d)/-2);background:var(--b);transform:rotateY(90deg) translateZ(calc(var(--w)/2))}
.solid i:nth-child(4){transform:rotateY(-90deg) translateZ(calc(var(--w)/2))}
.solid i:last-child{width:var(--w);height:var(--d);left:calc(var(--w)/-2);top:calc(var(--d)/-2);transform:rotateX(90deg) translateZ(calc(var(--h)/2));background:var(--c)}
.parcel i:last-child:after,.parcel i:nth-child(-n+2):after{content:"";position:absolute;left:39%;width:21%;height:100%;background:#fff9}
.parcel i:nth-child(-n+2):after{height:27%}.parcel i:nth-child(3):after,.parcel i:nth-child(4):after{content:"";position:absolute;inset:42% 16% 18% 30%;background:repeating-linear-gradient(90deg,#244343 0 1px,#fff 1px 3px);border:1px solid white}
@media(max-width:1150px){.top{gap:8px}.top button,.rail button{padding:0 11px}.grid{column-gap:12px}#work section+section nav{gap:7px}}
@media(max-width:960px){.rail{width:100%}.rail button{flex:auto}.top .push{margin-left:auto}.grid .one{grid-column:span 2}header small{display:none}#motionToggle{margin-left:auto}header #user{margin-left:0}.grid label{grid-column:span 2}}
@media(max-width:710px){main{margin:12px auto 22px;width:95%}.rail button{font-size:13px!important;padding:0 7px}.rail button svg{display:none}.top button[id]{font-size:13px!important}.top>button{font-size:13px;padding:0 9px;gap:5px}.top .push{margin-left:0}.top>button svg{display:none}.top{gap:6px}.grid{padding:15px;gap:14px 12px}.grid label,.grid .one{grid-column:span 1}.grid .wide,.grid .big,.grid .sap{grid-column:span 2}#work section:first-child nav{padding:8px 13px 12px;gap:6px}.scene{transform:scale(.86);flex-basis:84px}#titleBlock h2{font-size:19px}.meta{justify-content:center;padding:9px 5px;gap:6px}#entry .actions{padding:12px;justify-content:end}.actions small{width:100%}#work section+section nav{padding:14px 12px}#work nav select{flex:1;min-width:92px;padding:0 6px}#work footer{padding:10px 12px;gap:5px}#pager{margin-left:auto}#status{width:100%}.operator{flex-wrap:wrap}.operator label{min-width:110px}#prefs .panel{padding:14px}.actions{flex-wrap:wrap}header{padding:10px 3%;gap:6px}header #user{font-size:12px;padding:0 8px}header strong{font-size:16px}#motionToggle{width:31px;height:31px}#shiftNow{padding:9px 7px;margin-left:0}#historyTable .emptyCell{white-space:normal}}
@media(prefers-reduced-motion:reduce){*,*::before,*::after,dialog::backdrop{animation:none!important;transition:none!important;scroll-behavior:auto!important}}
html.quiet *,html.quiet *:before,html.quiet *:after,html.quiet dialog::backdrop{animation:none!important;transition:none!important;scroll-behavior:auto!important}
.scene{pointer-events:auto}
#historyTable th:first-child,#historyTable td.rowTools{position:sticky;left:0;z-index:2;box-shadow:2px 0 4px #16314312;padding:0 9px;text-align:center}
#historyTable th:first-child{z-index:3}
#historyTable .rowTools{background:#f7fafb;border-right:1px solid #d7e4e6;width:123px}
.rowTools div{display:flex;gap:3px;justify-content:center}.rowTools button{width:34px;height:34px;box-shadow:none;border-radius:8px;border:1px solid transparent;padding:0;background:transparent;color:#415974}
.rowTools button:nth-child(2){background:#dcf3e9;color:#006948}.rowTools button:last-child{color:#af4439}
.rowTools button:hover{background:white;border-color:#91b9b1}.rowTools button:last-child:hover{background:#ffebe8;border-color:#ebafa9}
.rowTools svg{width:17px;height:17px}
#historyTable th:first-child{min-width:122px}
#historyTable td:nth-child(4),#historyTable td:nth-child(7){font-weight:400;text-align:left}
#historyTable td:nth-child(4),#historyTable td:nth-child(8){text-align:center}
#historyTable td:nth-child(5),#historyTable td:nth-child(8){font-weight:700}
#historyTable .emptyCell div{position:sticky;left:0;max-width:92vw}
#modeInfo{background:#e3f6ee;border-top:1px solid #c7e7da;padding:10px 24px;font-size:13px;color:#075842;font-weight:600}
button.danger{background:#ae3428;color:white;border:0}#historyScroll{scroll-padding-left:124px}
#historyTable tr:hover td.rowTools{background:#f7fafb}
@media(max-width:710px){.rowTools button{width:31px}#historyTable th:first-child{min-width:105px}#historyTable td.rowTools{width:105px;padding:0 4px}.top>button{flex:1}#historyTable .emptyCell div{max-width:84vw}#motionToggle{margin-left:auto}}

#entry .actions{flex-wrap:wrap}#entry .actions small{flex:1 1 270px}#entry .actions button{flex-shrink:0}
#historyTable td.rowTools{z-index:1}#historyTable th{z-index:2}
#historyTable th:first-child{z-index:3}
@media(max-width:710px){#entry .actions small{flex-basis:100%}#entry .actions button{padding:0 10px;font-size:13px}#entry .actions{gap:6px}.top button#bmAction{min-width:auto}.meta{flex-wrap:wrap}#historyTable td.emptyCell{text-align:left}#historyTable .emptyCell div{text-align:center}}
@media(max-width:380px){.rail button{padding:0 4px;font-size:12px!important}.top>button{padding-inline:6px}.top button#bmAction{font-size:12px!important}#entry .actions button{padding:0 7px}.operator{padding:8px}}
</style>
<header><svg viewBox="0 0 32 32" fill="none" stroke="currentColor" stroke-width="2.3" stroke-linejoin="round"><path d="M16 2 29 9v14l-13 7L3 23V9zM3 9l13 7 13-7M16 16v14M10 5l13 7v6"/></svg><strong>Handover</strong><small class="push">Tài khoản PC</small><button id="motionToggle" onclick="toggleMotion()" aria-label="Giảm chuyển động"><i data-i="motion"></i></button><button onclick="account()" id="user"></button><span class="circle" id="avatar"></span><div id="shiftNow" aria-live="off"></div></header>
<p id="loading" style="text-align:center">Đang tải danh mục vật tư…</p><main inert><div class="flex top"><div class="rail" role="group" aria-label="Chức năng"><div id="indicator"></div><button id="ot" onclick="navigateTo('ot')"><i data-i="arrows"></i>Optimain Transfer</button><button id="wt" onclick="navigateTo('wt')"><i data-i="warehouse"></i>WH</button><button id="settingsBtn" onclick="navigateTo('settingsBtn')"><i data-i="tune"></i>Cài đặt</button></div><button class="push" onclick="storageMenu()"><i data-i="db"></i>Sao lưu</button><button id="bmAction" onclick="openBM()"><i data-i="file"></i>Điền BM No. &amp; giá</button><button id="exportBtn" class="primary" onclick="report()"><i data-i="down"></i>Xuất Excel</button></div><div id="prefs" hidden>
<section><nav><h2>Cập nhật dữ liệu</h2><span class="qty" id="totals"></span><a class="push" href="Database-Mau.xlsx" download>Tải file mẫu Excel · 6 sheet</a></nav>
<div class="panel"><div class="pair"><label>Danh mục<select id="type" onchange="schema();progress(0,'Chờ chọn file')"><option>Vật tư</option><option>Người nhận</option><option>Vietnamese · Remarks</option><option>COST CENTER</option></select></label><label>File Excel<input type="file" id="file" accept=".xlsx" onchange="progress(0,'Sẵn sàng')"></label></div>
<p id="schemaText"></p><div class="flex"><progress id="meter" value="0" max="100"></progress><b id="pct">0%</b><button class="primary" id="importBtn" onclick="readDb()">Cập nhật</button></div>
<p id="feedback" role="status">Chọn file để bắt đầu.</p><small>Để cập nhật BM và giá, vào Optimain Transfer → Điền BM No. &amp; giá.</small></div></section>
<section><nav><h2>Thiết lập chung</h2><span class="push qty">Lưu trong handover.db</span></nav>
<form class="panel" id="optionsForm"><div class="pair">
<label>Bắt đầu ca 1<input type="time" id="begin1" required></label><label>Chuyển sang ca 2<input type="time" id="begin2" required></label><label>Kết thúc ca 2<input type="time" id="finish2" required></label>
<label>Đơn vị khi SAP thiếu Unit<select id="defaultUnit"><option>PC<option>ROL<option>CAR<option>M<option>PAK</select></label>
<label>Chọn giá 201<select id="rule"><option value="first">Dòng hợp lệ đầu tiên</option><option value="qty">Ưu tiên khớp số lượng</option></select></label>
<label>Tab khi mở ứng dụng<select id="firstTab"><option value="op">Optimain Transfer</option><option value="wh">WH</option></select></label></div>
<h3>Tài khoản Windows và màu dòng theo Delivery by</h3><div id="operators"></div>
<div class="flex"><button type="button" onclick="operatorRow('','','#ffffff')">+ Người giao</button><button class="plain push" type="button" onclick="showCfg(defaults)">Đặt lại mặc định</button><button class="primary">Lưu cài đặt</button></div></form></section>
<section><nav><h2>Nhật ký hoạt động</h2><small>200 sự kiện mới nhất</small><button class="push" onclick="refreshLogs()">Làm mới</button><button onclick="downloadLogs()">Tải nhật ký</button></nav><div class="scroll"><table><thead><tr><th>Thời gian (VN)</th><th>Tài khoản</th><th>Trạng thái</th><th>Hoạt động</th></tr></thead><tbody id="events"></tbody></table></div></section>
</div>
<div id="work"><section><nav><div class="scene" id="scene" aria-hidden="true"><div class="rig" id="rig"><span class="solid " style="--x:0px;--y:15px;--z:0px;--w:54px;--h:5px;--d:48px;--a:#305065;--b:#163649;--c:#658b96"><i></i><i></i><i></i><i></i><i></i></span><span class="solid parcel" style="--x:-12px;--y:3px;--z:-11px;--w:23px;--h:19px;--d:21px;--a:#467b83;--b:#225562;--c:#93c8c4"><i></i><i></i><i></i><i></i><i></i></span><span class="solid parcel" style="--x:12px;--y:3px;--z:-11px;--w:23px;--h:19px;--d:21px;--a:#1b9c83;--b:#08695f;--c:#69dfb8"><i></i><i></i><i></i><i></i><i></i></span><span class="solid parcel" style="--x:-12px;--y:3px;--z:11px;--w:23px;--h:19px;--d:21px;--a:#14ab81;--b:#00765a;--c:#70e1b0"><i></i><i></i><i></i><i></i><i></i></span><span class="solid parcel" style="--x:12px;--y:3px;--z:11px;--w:23px;--h:19px;--d:21px;--a:#f1ad48;--b:#c47c32;--c:#ffda84"><i></i><i></i><i></i><i></i><i></i></span><span class="solid parcel" style="--x:-6px;--y:-16px;--z:-5px;--w:24px;--h:18px;--d:23px;--a:#92dd74;--b:#54ac61;--c:#ceffa7"><i></i><i></i><i></i><i></i><i></i></span></div></div><div id="titleBlock"><small id="formTag">Optimain Transfer</small><h2 id="formTitle">Nhập vật tư</h2></div><div class="push flex meta" id="meta"></div><select id="manualShift" aria-label="Chọn ca ngoài giờ" onchange="time()" hidden><option value="">Chọn ca ngoài giờ</option><option value="1">Ca 1</option><option value="2">Ca 2</option></select></nav>
<div id="modeInfo" hidden role="status"></div><form id="entry"><div class="grid">
<label class="sap wide">SAP No<input id="sap" list="codes" required title="F2 · Nhập hoặc quét mã SAP" aria-keyshortcuts="F2" placeholder="Nhập hoặc quét mã SAP" oninput="lookup()"><i data-i="scan"></i></label>
<label class="big">Name<small>Tự điền</small><input readonly id="part" placeholder="Tên vật tư"></label>
<label>MPN No<input id="mpn" readonly placeholder="Theo SAP"></label>
<label>Qty<div class="step"><button type="button" aria-label="Giảm số lượng" onclick="q.stepDown()">−</button><input id="q" aria-label="Số lượng" type="number" value="1" min="1" required><button type="button" aria-label="Tăng số lượng" onclick="q.stepUp()">+</button></div></label>
<label class="one">Unit<select id="unit"><option>PC<option>ROL<option>CAR<option>M<option>PAK</select></label>
<label class="wide">Receiver<input id="rec" list="names" required placeholder="Nhập người nhận" oninput="receiver()"></label>
<label><span id="localLabel">Location</span><input id="loc" oninput="costLookup()" list="places" required placeholder="Chọn hoặc nhập"></label>
<label>COST CENTER<small id="costSource"></small><input id="cost" oninput="costSource.textContent='Nhập tay'" list="centers" required placeholder="Chọn hoặc nhập"></label>
<label>Delivery by<input readonly id="by"></label>
<label class="wide"><span id="remarkLabel">Remark</span><small id="remarkOrigin"></small><select hidden id="choice"></select><input id="note" placeholder="Thêm ghi chú"></label>
</div><div class="flex actions"><small class="flex"><i data-i="info"></i><span id="hint"></span></small><button class="plain push" type="button" onclick="resetEntry()" id="resetLabel">Nhập lại</button><button type="submit" id="saveNext" hidden>Lưu và nhập tiếp</button><button class="primary" id="submitEntry"><i data-i="plus"></i>Thêm dòng</button></div></form></section>
<section><nav><i data-i="list"></i><h2>Lịch sử bàn giao</h2><span class="qty" id="count"></span><input class="push" type="search" placeholder="Tìm SAP, tên vật tư, người nhận…" id="search" aria-label="Tìm kiếm lịch sử" aria-keyshortcuts="Control+k" title="Ctrl + K" oninput="draw()"><select id="yearFilter" aria-label="Năm" onchange="yearChange()"></select><select id="week" aria-label="Tuần" onchange="draw()"></select><select id="locationFilter" aria-label="Vị trí" onchange="draw()"></select></nav><div id="historyScroll" class="scroll" tabindex="0" role="region" aria-label="Lịch sử bàn giao"><table id="historyTable"><thead id="heads"></thead><tbody id="rows"></tbody></table></div><footer><span id="status"></span><div id="pager" hidden><button id="prevPage" onclick="draw(page-1)" aria-label="Trang trước">‹</button><span id="paging"></span><button id="nextPage" onclick="draw(page+1)" aria-label="Trang sau">›</button></div><small class="push">F2 · Nhập SAP &nbsp; / &nbsp; Ctrl + K · Tìm kiếm</small></footer></section></div></main>
<datalist id="codes"></datalist><datalist id="names"></datalist><datalist id="places"></datalist><datalist id="centers"><option>5244041000<option>5244042000</datalist><dialog id="modal"></dialog><div id="toast" role="status"></div>
<script>/*# Blue Oak Model License

Version 1.0.0

## Purpose

This license gives everyone as much permission to work with
this software as possible, while protecting contributors
from liability.

## Acceptance

In order to receive this license, you must agree to its
rules.  The rules of this license are both obligations
under that agreement and conditions to your license.
You must not do anything with this software that triggers
a rule that you cannot or will not follow.

## Copyright

Each contributor licenses you to do everything with this
software that would otherwise infringe that contributor's
copyright in it.

## Notices

You must ensure that everyone who gets a copy of
any part of this software from you, with or without
changes, also gets the text of this license or a link to
<https://blueoakcouncil.org/license/1.0.0>.

## Excuse

If anyone notifies you in writing that you have not
complied with [Notices](#notices), you can keep your
license by taking all practical steps to comply within 30
days after the notice.  If you do not do so, your license
ends immediately.

## Patent

Each contributor licenses you to do everything with this
software that would otherwise infringe any patent claims
they can license or become able to license.

## Reliability

No contributor can revoke this license.

## No Liability

***As far as the law allows, this software comes as is,
without any warranty or condition, and no contributor
will be liable to anyone for any damages related to this
software or this license, under any kind of legal claim.***
*/
;(function (sax) {
  // wrapper for non-node envs
  sax.parser = function (strict, opt) {
    return new SAXParser(strict, opt)
  }
  sax.SAXParser = SAXParser
  sax.SAXStream = SAXStream
  sax.createStream = createStream

  // When we pass the MAX_BUFFER_LENGTH position, start checking for buffer overruns.
  // When we check, schedule the next check for MAX_BUFFER_LENGTH - (max(buffer lengths)),
  // since that's the earliest that a buffer overrun could occur.  This way, checks are
  // as rare as required, but as often as necessary to ensure never crossing this bound.
  // Furthermore, buffers are only tested at most once per write(), so passing a very
  // large string into write() might have undesirable effects, but this is manageable by
  // the caller, so it is assumed to be safe.  Thus, a call to write() may, in the extreme
  // edge case, result in creating at most one complete copy of the string passed in.
  // Set to Infinity to have unlimited buffers.
  sax.MAX_BUFFER_LENGTH = 64 * 1024

  var buffers = [
    'comment',
    'sgmlDecl',
    'textNode',
    'tagName',
    'doctype',
    'procInstName',
    'procInstBody',
    'entity',
    'attribName',
    'attribValue',
    'cdata',
    'script',
  ]

  sax.EVENTS = [
    'text',
    'processinginstruction',
    'sgmldeclaration',
    'doctype',
    'comment',
    'opentagstart',
    'attribute',
    'opentag',
    'closetag',
    'opencdata',
    'cdata',
    'closecdata',
    'error',
    'end',
    'ready',
    'script',
    'opennamespace',
    'closenamespace',
  ]

  function SAXParser(strict, opt) {
    if (!(this instanceof SAXParser)) {
      return new SAXParser(strict, opt)
    }

    var parser = this
    clearBuffers(parser)
    parser.q = parser.c = ''
    parser.bufferCheckPosition = sax.MAX_BUFFER_LENGTH
    parser.encoding = null;
    parser.opt = opt || {}
    parser.opt.lowercase = parser.opt.lowercase || parser.opt.lowercasetags
    parser.looseCase = parser.opt.lowercase ? 'toLowerCase' : 'toUpperCase'
    parser.opt.maxEntityCount = parser.opt.maxEntityCount || 512
    parser.opt.maxEntityDepth = parser.opt.maxEntityDepth || 4
    parser.entityCount = parser.entityDepth = 0
    parser.tags = []
    parser.closed = parser.closedRoot = parser.sawRoot = false
    parser.tag = parser.error = null
    parser.strict = !!strict
    parser.noscript = !!(strict || parser.opt.noscript)
    parser.state = S.BEGIN
    parser.strictEntities = parser.opt.strictEntities
    parser.ENTITIES =
      parser.strictEntities ?
        Object.create(sax.XML_ENTITIES)
      : Object.create(sax.ENTITIES)
    parser.attribList = []

    // namespaces form a prototype chain.
    // it always points at the current tag,
    // which protos to its parent tag.
    if (parser.opt.xmlns) {
      parser.ns = Object.create(rootNS)
    }

    // disallow unquoted attribute values if not otherwise configured
    // and strict mode is true
    if (parser.opt.unquotedAttributeValues === undefined) {
      parser.opt.unquotedAttributeValues = !strict
    }

    // mostly just for error reporting
    parser.trackPosition = parser.opt.position !== false
    if (parser.trackPosition) {
      parser.position = parser.line = parser.column = 0
    }
    emit(parser, 'onready')
  }

  if (!Object.create) {
    Object.create = function (o) {
      function F() {}
      F.prototype = o
      var newf = new F()
      return newf
    }
  }

  if (!Object.keys) {
    Object.keys = function (o) {
      var a = []
      for (var i in o) if (o.hasOwnProperty(i)) a.push(i)
      return a
    }
  }

  function checkBufferLength(parser) {
    var maxAllowed = Math.max(sax.MAX_BUFFER_LENGTH, 10)
    var maxActual = 0
    for (var i = 0, l = buffers.length; i < l; i++) {
      var len = parser[buffers[i]].length
      if (len > maxAllowed) {
        // Text/cdata nodes can get big, and since they're buffered,
        // we can get here under normal conditions.
        // Avoid issues by emitting the text node now,
        // so at least it won't get any bigger.
        switch (buffers[i]) {
          case 'textNode':
            closeText(parser)
            break

          case 'cdata':
            emitNode(parser, 'oncdata', parser.cdata)
            parser.cdata = ''
            break

          case 'script':
            emitNode(parser, 'onscript', parser.script)
            parser.script = ''
            break

          default:
            error(parser, 'Max buffer length exceeded: ' + buffers[i])
        }
      }
      maxActual = Math.max(maxActual, len)
    }
    // schedule the next check for the earliest possible buffer overrun.
    var m = sax.MAX_BUFFER_LENGTH - maxActual
    parser.bufferCheckPosition = m + parser.position
  }

  function clearBuffers(parser) {
    for (var i = 0, l = buffers.length; i < l; i++) {
      parser[buffers[i]] = ''
    }
  }

  function flushBuffers(parser) {
    closeText(parser)
    if (parser.cdata !== '') {
      emitNode(parser, 'oncdata', parser.cdata)
      parser.cdata = ''
    }
    if (parser.script !== '') {
      emitNode(parser, 'onscript', parser.script)
      parser.script = ''
    }
  }

  SAXParser.prototype = {
    end: function () {
      end(this)
    },
    write: write,
    resume: function () {
      this.error = null
      return this
    },
    close: function () {
      return this.write(null)
    },
    flush: function () {
      flushBuffers(this)
    },
  }

  var Stream
  try {
    Stream = require('stream').Stream
  } catch (ex) {
    Stream = function () {}
  }
  if (!Stream) Stream = function () {}

  var streamWraps = sax.EVENTS.filter(function (ev) {
    return ev !== 'error' && ev !== 'end'
  })

  function createStream(strict, opt) {
    return new SAXStream(strict, opt)
  }

  function determineBufferEncoding(data, isEnd) {
    // BOM-based detection is the most reliable signal when present.
    if (data.length >= 2) {
      if (data[0] === 0xff && data[1] === 0xfe) {
        return 'utf-16le'
      }

      if (data[0] === 0xfe && data[1] === 0xff) {
        return 'utf-16be'
      }
    }

    if (data.length >= 3 && data[0] === 0xef && data[1] === 0xbb && data[2] === 0xbf) {
      return 'utf8'
    }

    if (data.length >= 4) {
      // XML documents without a BOM still start with "<?xml", which is enough
      // to distinguish UTF-16LE/BE from UTF-8 by looking at the zero bytes.
      if (data[0] === 0x3c && data[1] === 0x00 && data[2] === 0x3f && data[3] === 0x00) {
        return 'utf-16le'
      }

      if (data[0] === 0x00 && data[1] === 0x3c && data[2] === 0x00 && data[3] === 0x3f) {
        return 'utf-16be'
      }

      return 'utf8'
    }

    return isEnd ? 'utf8' : null
  }

  function SAXStream(strict, opt) {
    if (!(this instanceof SAXStream)) {
      return new SAXStream(strict, opt)
    }

    Stream.apply(this)

    this._parser = new SAXParser(strict, opt)
    this.writable = true
    this.readable = true

    var me = this

    this._parser.onend = function () {
      me.emit('end')
    }

    this._parser.onerror = function (er) {
      me.emit('error', er)

      // if didn't throw, then means error was handled.
      // go ahead and clear error, so we can write again.
      me._parser.error = null
    }

    this._decoder = null
    this._decoderBuffer = null
    streamWraps.forEach(function (ev) {
      Object.defineProperty(me, 'on' + ev, {
        get: function () {
          return me._parser['on' + ev]
        },
        set: function (h) {
          if (!h) {
            me.removeAllListeners(ev)
            me._parser['on' + ev] = h
            return h
          }
          me.on(ev, h)
        },
        enumerable: true,
        configurable: false,
      })
    })
  }

  SAXStream.prototype = Object.create(Stream.prototype, {
    constructor: {
      value: SAXStream,
    },
  })

  SAXStream.prototype._decodeBuffer = function (data, isEnd) {
    if (this._decoderBuffer) {
      // Keep incomplete leading bytes until we have enough data to infer the
      // stream encoding, then decode the buffered prefix together with the next chunk.
      data = Buffer.concat([this._decoderBuffer, data])
      this._decoderBuffer = null
    }

    if (!this._decoder) {
      var encoding = determineBufferEncoding(data, isEnd)
      if (!encoding) {
        // A very short first chunk may not contain enough bytes to detect the
        // encoding yet, so defer decoding until the next write/end call.
        this._decoderBuffer = data
        return ''
      }

      // Store the detected transport encoding so strict mode can compare it
      // with the optional encoding declared in the XML prolog later on.
      this._parser.encoding = encoding
      this._decoder = new TextDecoder(encoding)
    }

    return this._decoder.decode(data, { stream: !isEnd })
  }

  SAXStream.prototype.write = function (data) {
    if (
      typeof Buffer === 'function' &&
      typeof Buffer.isBuffer === 'function' &&
      Buffer.isBuffer(data)
    ) {
      data = this._decodeBuffer(data, false)
    } else if (this._decoderBuffer) {
      // Flush any buffered binary prefix before handling a string chunk.
      // This only matters if the caller mixes Buffer and string writes (used in test).
      var remaining = this._decodeBuffer(Buffer.alloc(0), true)
      if (remaining) {
        this._parser.write(remaining)
        this.emit('data', remaining)
      }
    }

    this._parser.write(data.toString())
    this.emit('data', data)
    return true
  }

  SAXStream.prototype.end = function (chunk) {
    if (chunk && chunk.length) {
      this.write(chunk)
    }
    // Flush any remaining decoded data from the TextDecoder
    if (this._decoderBuffer) {
      var finalChunk = this._decodeBuffer(Buffer.alloc(0), true)
      if (finalChunk) {
        this._parser.write(finalChunk)
        this.emit('data', finalChunk)
      }
    } else if (this._decoder) {
      var remaining = this._decoder.decode()
      if (remaining) {
        this._parser.write(remaining)
        this.emit('data', remaining)
      }
    }
    this._parser.end()
    return true
  }

  SAXStream.prototype.on = function (ev, handler) {
    var me = this
    if (!me._parser['on' + ev] && streamWraps.indexOf(ev) !== -1) {
      me._parser['on' + ev] = function () {
        var args =
          arguments.length === 1 ?
            [arguments[0]]
          : Array.apply(null, arguments)
        args.splice(0, 0, ev)
        me.emit.apply(me, args)
      }
    }

    return Stream.prototype.on.call(me, ev, handler)
  }

  // this really needs to be replaced with character classes.
  // XML allows all manner of ridiculous numbers and digits.
  var CDATAre = /^\[CDATA\[$/i
  var DOCTYPEre = /^DOCTYPE$/i
  var XML_NAMESPACE = 'http://www.w3.org/XML/1998/namespace'
  var XMLNS_NAMESPACE = 'http://www.w3.org/2000/xmlns/'
  var rootNS = { xml: XML_NAMESPACE, xmlns: XMLNS_NAMESPACE }

  // http://www.w3.org/TR/REC-xml/#NT-NameStartChar
  // This implementation works on strings, a single character at a time
  // as such, it cannot ever support astral-plane characters (10000-EFFFF)
  // without a significant breaking change to either this  parser, or the
  // JavaScript language.  Implementation of an emoji-capable xml parser
  // is left as an exercise for the reader.
  var nameStart =
    /[:_A-Za-z\u00C0-\u00D6\u00D8-\u00F6\u00F8-\u02FF\u0370-\u037D\u037F-\u1FFF\u200C-\u200D\u2070-\u218F\u2C00-\u2FEF\u3001-\uD7FF\uF900-\uFDCF\uFDF0-\uFFFD]/

  var nameBody =
    /[:_A-Za-z\u00C0-\u00D6\u00D8-\u00F6\u00F8-\u02FF\u0370-\u037D\u037F-\u1FFF\u200C-\u200D\u2070-\u218F\u2C00-\u2FEF\u3001-\uD7FF\uF900-\uFDCF\uFDF0-\uFFFD\u00B7\u0300-\u036F\u203F-\u2040.\d-]/

  var entityStart =
    /[#:_A-Za-z\u00C0-\u00D6\u00D8-\u00F6\u00F8-\u02FF\u0370-\u037D\u037F-\u1FFF\u200C-\u200D\u2070-\u218F\u2C00-\u2FEF\u3001-\uD7FF\uF900-\uFDCF\uFDF0-\uFFFD]/
  var entityBody =
    /[#:_A-Za-z\u00C0-\u00D6\u00D8-\u00F6\u00F8-\u02FF\u0370-\u037D\u037F-\u1FFF\u200C-\u200D\u2070-\u218F\u2C00-\u2FEF\u3001-\uD7FF\uF900-\uFDCF\uFDF0-\uFFFD\u00B7\u0300-\u036F\u203F-\u2040.\d-]/

  function isWhitespace(c) {
    return c === ' ' || c === '\n' || c === '\r' || c === '\t'
  }

  function isQuote(c) {
    return c === '"' || c === "'"
  }

  function isAttribEnd(c) {
    return c === '>' || isWhitespace(c)
  }

  function isMatch(regex, c) {
    return regex.test(c)
  }

  function notMatch(regex, c) {
    return !isMatch(regex, c)
  }

  var S = 0
  sax.STATE = {
    BEGIN: S++, // leading byte order mark or whitespace
    BEGIN_WHITESPACE: S++, // leading whitespace
    TEXT: S++, // general stuff
    TEXT_ENTITY: S++, // &amp and such.
    OPEN_WAKA: S++, // <
    SGML_DECL: S++, // <!BLARG
    SGML_DECL_QUOTED: S++, // <!BLARG foo "bar
    DOCTYPE: S++, // <!DOCTYPE
    DOCTYPE_QUOTED: S++, // <!DOCTYPE "//blah
    DOCTYPE_DTD: S++, // <!DOCTYPE "//blah" [ ...
    DOCTYPE_DTD_QUOTED: S++, // <!DOCTYPE "//blah" [ "foo
    COMMENT_STARTING: S++, // <!-
    COMMENT: S++, // <!--
    COMMENT_ENDING: S++, // <!-- blah -
    COMMENT_ENDED: S++, // <!-- blah --
    CDATA: S++, // <![CDATA[ something
    CDATA_ENDING: S++, // ]
    CDATA_ENDING_2: S++, // ]]
    PROC_INST: S++, // <?hi
    PROC_INST_BODY: S++, // <?hi there
    PROC_INST_ENDING: S++, // <?hi "there" ?
    OPEN_TAG: S++, // <strong
    OPEN_TAG_SLASH: S++, // <strong /
    ATTRIB: S++, // <a
    ATTRIB_NAME: S++, // <a foo
    ATTRIB_NAME_SAW_WHITE: S++, // <a foo _
    ATTRIB_VALUE: S++, // <a foo=
    ATTRIB_VALUE_QUOTED: S++, // <a foo="bar
    ATTRIB_VALUE_CLOSED: S++, // <a foo="bar"
    ATTRIB_VALUE_UNQUOTED: S++, // <a foo=bar
    ATTRIB_VALUE_ENTITY_Q: S++, // <foo bar="&quot;"
    ATTRIB_VALUE_ENTITY_U: S++, // <foo bar=&quot
    CLOSE_TAG: S++, // </a
    CLOSE_TAG_SAW_WHITE: S++, // </a   >
    SCRIPT: S++, // <script> ...
    SCRIPT_ENDING: S++, // <script> ... <
  }

  sax.XML_ENTITIES = Object.assign(Object.create(null), {
    amp: '&',
    gt: '>',
    lt: '<',
    quot: '"',
    apos: "'",
  })

  sax.ENTITIES = Object.assign(Object.create(null), {
    amp: '&',
    gt: '>',
    lt: '<',
    quot: '"',
    apos: "'",
    AElig: 198,
    Aacute: 193,
    Acirc: 194,
    Agrave: 192,
    Aring: 197,
    Atilde: 195,
    Auml: 196,
    Ccedil: 199,
    ETH: 208,
    Eacute: 201,
    Ecirc: 202,
    Egrave: 200,
    Euml: 203,
    Iacute: 205,
    Icirc: 206,
    Igrave: 204,
    Iuml: 207,
    Ntilde: 209,
    Oacute: 211,
    Ocirc: 212,
    Ograve: 210,
    Oslash: 216,
    Otilde: 213,
    Ouml: 214,
    THORN: 222,
    Uacute: 218,
    Ucirc: 219,
    Ugrave: 217,
    Uuml: 220,
    Yacute: 221,
    aacute: 225,
    acirc: 226,
    aelig: 230,
    agrave: 224,
    aring: 229,
    atilde: 227,
    auml: 228,
    ccedil: 231,
    eacute: 233,
    ecirc: 234,
    egrave: 232,
    eth: 240,
    euml: 235,
    iacute: 237,
    icirc: 238,
    igrave: 236,
    iuml: 239,
    ntilde: 241,
    oacute: 243,
    ocirc: 244,
    ograve: 242,
    oslash: 248,
    otilde: 245,
    ouml: 246,
    szlig: 223,
    thorn: 254,
    uacute: 250,
    ucirc: 251,
    ugrave: 249,
    uuml: 252,
    yacute: 253,
    yuml: 255,
    copy: 169,
    reg: 174,
    nbsp: 160,
    iexcl: 161,
    cent: 162,
    pound: 163,
    curren: 164,
    yen: 165,
    brvbar: 166,
    sect: 167,
    uml: 168,
    ordf: 170,
    laquo: 171,
    not: 172,
    shy: 173,
    macr: 175,
    deg: 176,
    plusmn: 177,
    sup1: 185,
    sup2: 178,
    sup3: 179,
    acute: 180,
    micro: 181,
    para: 182,
    middot: 183,
    cedil: 184,
    ordm: 186,
    raquo: 187,
    frac14: 188,
    frac12: 189,
    frac34: 190,
    iquest: 191,
    times: 215,
    divide: 247,
    OElig: 338,
    oelig: 339,
    Scaron: 352,
    scaron: 353,
    Yuml: 376,
    fnof: 402,
    circ: 710,
    tilde: 732,
    Alpha: 913,
    Beta: 914,
    Gamma: 915,
    Delta: 916,
    Epsilon: 917,
    Zeta: 918,
    Eta: 919,
    Theta: 920,
    Iota: 921,
    Kappa: 922,
    Lambda: 923,
    Mu: 924,
    Nu: 925,
    Xi: 926,
    Omicron: 927,
    Pi: 928,
    Rho: 929,
    Sigma: 931,
    Tau: 932,
    Upsilon: 933,
    Phi: 934,
    Chi: 935,
    Psi: 936,
    Omega: 937,
    alpha: 945,
    beta: 946,
    gamma: 947,
    delta: 948,
    epsilon: 949,
    zeta: 950,
    eta: 951,
    theta: 952,
    iota: 953,
    kappa: 954,
    lambda: 955,
    mu: 956,
    nu: 957,
    xi: 958,
    omicron: 959,
    pi: 960,
    rho: 961,
    sigmaf: 962,
    sigma: 963,
    tau: 964,
    upsilon: 965,
    phi: 966,
    chi: 967,
    psi: 968,
    omega: 969,
    thetasym: 977,
    upsih: 978,
    piv: 982,
    ensp: 8194,
    emsp: 8195,
    thinsp: 8201,
    zwnj: 8204,
    zwj: 8205,
    lrm: 8206,
    rlm: 8207,
    ndash: 8211,
    mdash: 8212,
    lsquo: 8216,
    rsquo: 8217,
    sbquo: 8218,
    ldquo: 8220,
    rdquo: 8221,
    bdquo: 8222,
    dagger: 8224,
    Dagger: 8225,
    bull: 8226,
    hellip: 8230,
    permil: 8240,
    prime: 8242,
    Prime: 8243,
    lsaquo: 8249,
    rsaquo: 8250,
    oline: 8254,
    frasl: 8260,
    euro: 8364,
    image: 8465,
    weierp: 8472,
    real: 8476,
    trade: 8482,
    alefsym: 8501,
    larr: 8592,
    uarr: 8593,
    rarr: 8594,
    darr: 8595,
    harr: 8596,
    crarr: 8629,
    lArr: 8656,
    uArr: 8657,
    rArr: 8658,
    dArr: 8659,
    hArr: 8660,
    forall: 8704,
    part: 8706,
    exist: 8707,
    empty: 8709,
    nabla: 8711,
    isin: 8712,
    notin: 8713,
    ni: 8715,
    prod: 8719,
    sum: 8721,
    minus: 8722,
    lowast: 8727,
    radic: 8730,
    prop: 8733,
    infin: 8734,
    ang: 8736,
    and: 8743,
    or: 8744,
    cap: 8745,
    cup: 8746,
    int: 8747,
    there4: 8756,
    sim: 8764,
    cong: 8773,
    asymp: 8776,
    ne: 8800,
    equiv: 8801,
    le: 8804,
    ge: 8805,
    sub: 8834,
    sup: 8835,
    nsub: 8836,
    sube: 8838,
    supe: 8839,
    oplus: 8853,
    otimes: 8855,
    perp: 8869,
    sdot: 8901,
    lceil: 8968,
    rceil: 8969,
    lfloor: 8970,
    rfloor: 8971,
    lang: 9001,
    rang: 9002,
    loz: 9674,
    spades: 9824,
    clubs: 9827,
    hearts: 9829,
    diams: 9830,
  })

  Object.keys(sax.ENTITIES).forEach(function (key) {
    var e = sax.ENTITIES[key]
    var s = typeof e === 'number' ? String.fromCharCode(e) : e
    sax.ENTITIES[key] = s
  })

  for (var s in sax.STATE) {
    sax.STATE[sax.STATE[s]] = s
  }

  // shorthand
  S = sax.STATE

  function emit(parser, event, data) {
    parser[event] && parser[event](data)
  }

  function getDeclaredEncoding(body) {
    var match = body && body.match(/(?:^|\s)encoding\s*=\s*(['"])([^'"]+)\1/i)
    return match ? match[2] : null
  }

  function normalizeEncodingName(encoding) {
    if (!encoding) {
      return null
    }

    return encoding.toLowerCase().replace(/[^a-z0-9]/g, '')
  }

  function encodingsMatch(detectedEncoding, declaredEncoding) {
    const detected = normalizeEncodingName(detectedEncoding)
    const declared = normalizeEncodingName(declaredEncoding)

    if (!detected || !declared) {
      return true
    }

    if (declared === 'utf16') {
      return detected === 'utf16le' || detected === 'utf16be'
    }

    return detected === declared
  }

  function validateXmlDeclarationEncoding(parser, data) {
    if (
      !parser.strict ||
      !parser.encoding ||
      !data ||
      data.name !== 'xml'
    ) {
      return
    }

    var declaredEncoding = getDeclaredEncoding(data.body)
    if (
      declaredEncoding &&
      !encodingsMatch(parser.encoding, declaredEncoding)
    ) {
      strictFail(
        parser,
        'XML declaration encoding ' +
          declaredEncoding +
          ' does not match detected stream encoding ' +
          parser.encoding.toUpperCase()
      )
    }
  }

  function emitNode(parser, nodeType, data) {
    if (parser.textNode) closeText(parser)
    emit(parser, nodeType, data)
  }

  function closeText(parser) {
    parser.textNode = textopts(parser.opt, parser.textNode)
    if (parser.textNode) emit(parser, 'ontext', parser.textNode)
    parser.textNode = ''
  }

  function textopts(opt, text) {
    if (opt.trim) text = text.trim()
    if (opt.normalize) text = text.replace(/\s+/g, ' ')
    return text
  }

  function error(parser, er) {
    closeText(parser)
    if (parser.trackPosition) {
      er +=
        '\nLine: ' +
        parser.line +
        '\nColumn: ' +
        parser.column +
        '\nChar: ' +
        parser.c
    }
    er = new Error(er)
    parser.error = er
    emit(parser, 'onerror', er)
    return parser
  }

  function end(parser) {
    if (parser.sawRoot && !parser.closedRoot)
      strictFail(parser, 'Unclosed root tag')
    if (
      parser.state !== S.BEGIN &&
      parser.state !== S.BEGIN_WHITESPACE &&
      parser.state !== S.TEXT
    ) {
      error(parser, 'Unexpected end')
    }
    closeText(parser)
    parser.c = ''
    parser.closed = true
    emit(parser, 'onend')
    SAXParser.call(parser, parser.strict, parser.opt)
    return parser
  }

  function strictFail(parser, message) {
    if (typeof parser !== 'object' || !(parser instanceof SAXParser)) {
      throw new Error('bad call to strictFail')
    }
    if (parser.strict) {
      error(parser, message)
    }
  }

  function newTag(parser) {
    if (!parser.strict) parser.tagName = parser.tagName[parser.looseCase]()
    var parent = parser.tags[parser.tags.length - 1] || parser
    var tag = (parser.tag = { name: parser.tagName, attributes: {} })

    // will be overridden if tag contails an xmlns="foo" or xmlns:foo="bar"
    if (parser.opt.xmlns) {
      tag.ns = parent.ns
    }
    parser.attribList.length = 0
    emitNode(parser, 'onopentagstart', tag)
  }

  function qname(name, attribute) {
    var i = name.indexOf(':')
    var qualName = i < 0 ? ['', name] : name.split(':')
    var prefix = qualName[0]
    var local = qualName[1]

    // <x "xmlns"="http://foo">
    if (attribute && name === 'xmlns') {
      prefix = 'xmlns'
      local = ''
    }

    return { prefix: prefix, local: local }
  }

  function attrib(parser) {
    if (!parser.strict) {
      parser.attribName = parser.attribName[parser.looseCase]()
    }

    if (
      parser.attribList.indexOf(parser.attribName) !== -1 ||
      parser.tag.attributes.hasOwnProperty(parser.attribName)
    ) {
      parser.attribName = parser.attribValue = ''
      return
    }

    if (parser.opt.xmlns) {
      var qn = qname(parser.attribName, true)
      var prefix = qn.prefix
      var local = qn.local

      if (prefix === 'xmlns') {
        // namespace binding attribute. push the binding into scope
        if (local === 'xml' && parser.attribValue !== XML_NAMESPACE) {
          strictFail(
            parser,
            'xml: prefix must be bound to ' +
              XML_NAMESPACE +
              '\n' +
              'Actual: ' +
              parser.attribValue
          )
        } else if (
          local === 'xmlns' &&
          parser.attribValue !== XMLNS_NAMESPACE
        ) {
          strictFail(
            parser,
            'xmlns: prefix must be bound to ' +
              XMLNS_NAMESPACE +
              '\n' +
              'Actual: ' +
              parser.attribValue
          )
        } else {
          var tag = parser.tag
          var parent = parser.tags[parser.tags.length - 1] || parser
          if (tag.ns === parent.ns) {
            tag.ns = Object.create(parent.ns)
          }
          tag.ns[local] = parser.attribValue
        }
      }

      // defer onattribute events until all attributes have been seen
      // so any new bindings can take effect. preserve attribute order
      // so deferred events can be emitted in document order
      parser.attribList.push([parser.attribName, parser.attribValue])
    } else {
      // in non-xmlns mode, we can emit the event right away
      parser.tag.attributes[parser.attribName] = parser.attribValue
      emitNode(parser, 'onattribute', {
        name: parser.attribName,
        value: parser.attribValue,
      })
    }

    parser.attribName = parser.attribValue = ''
  }

  function openTag(parser, selfClosing) {
    if (parser.opt.xmlns) {
      // emit namespace binding events
      var tag = parser.tag

      // add namespace info to tag
      var qn = qname(parser.tagName)
      tag.prefix = qn.prefix
      tag.local = qn.local
      tag.uri = tag.ns[qn.prefix] || ''

      if (tag.prefix && !tag.uri) {
        strictFail(
          parser,
          'Unbound namespace prefix: ' + JSON.stringify(parser.tagName)
        )
        tag.uri = qn.prefix
      }

      var parent = parser.tags[parser.tags.length - 1] || parser
      if (tag.ns && parent.ns !== tag.ns) {
        Object.keys(tag.ns).forEach(function (p) {
          emitNode(parser, 'onopennamespace', {
            prefix: p,
            uri: tag.ns[p],
          })
        })
      }

      // handle deferred onattribute events
      // Note: do not apply default ns to attributes:
      //   http://www.w3.org/TR/REC-xml-names/#defaulting
      for (var i = 0, l = parser.attribList.length; i < l; i++) {
        var nv = parser.attribList[i]
        var name = nv[0]
        var value = nv[1]
        var qualName = qname(name, true)
        var prefix = qualName.prefix
        var local = qualName.local
        var uri = prefix === '' ? '' : tag.ns[prefix] || ''
        var a = {
          name: name,
          value: value,
          prefix: prefix,
          local: local,
          uri: uri,
        }

        // if there's any attributes with an undefined namespace,
        // then fail on them now.
        if (prefix && prefix !== 'xmlns' && !uri) {
          strictFail(
            parser,
            'Unbound namespace prefix: ' + JSON.stringify(prefix)
          )
          a.uri = prefix
        }
        parser.tag.attributes[name] = a
        emitNode(parser, 'onattribute', a)
      }
      parser.attribList.length = 0
    }

    parser.tag.isSelfClosing = !!selfClosing

    // process the tag
    parser.sawRoot = true
    parser.tags.push(parser.tag)
    emitNode(parser, 'onopentag', parser.tag)
    if (!selfClosing) {
      // special case for <script> in non-strict mode.
      if (!parser.noscript && parser.tagName.toLowerCase() === 'script') {
        parser.state = S.SCRIPT
      } else {
        parser.state = S.TEXT
      }
      parser.tag = null
      parser.tagName = ''
    }
    parser.attribName = parser.attribValue = ''
    parser.attribList.length = 0
  }

  function closeTag(parser) {
    if (!parser.tagName) {
      strictFail(parser, 'Weird empty close tag.')
      parser.textNode += '</>'
      parser.state = S.TEXT
      return
    }

    if (parser.script) {
      if (parser.tagName !== 'script') {
        parser.script += '</' + parser.tagName + '>'
        parser.tagName = ''
        parser.state = S.SCRIPT
        return
      }
      emitNode(parser, 'onscript', parser.script)
      parser.script = ''
    }

    // first make sure that the closing tag actually exists.
    // <a><b></c></b></a> will close everything, otherwise.
    var t = parser.tags.length
    var tagName = parser.tagName
    if (!parser.strict) {
      tagName = tagName[parser.looseCase]()
    }
    var closeTo = tagName
    while (t--) {
      var close = parser.tags[t]
      if (close.name !== closeTo) {
        // fail the first time in strict mode
        strictFail(parser, 'Unexpected close tag')
      } else {
        break
      }
    }

    // didn't find it.  we already failed for strict, so just abort.
    if (t < 0) {
      strictFail(parser, 'Unmatched closing tag: ' + parser.tagName)
      parser.textNode += '</' + parser.tagName + '>'
      parser.state = S.TEXT
      return
    }
    parser.tagName = tagName
    var s = parser.tags.length
    while (s-- > t) {
      var tag = (parser.tag = parser.tags.pop())
      parser.tagName = parser.tag.name
      emitNode(parser, 'onclosetag', parser.tagName)

      var x = {}
      for (var i in tag.ns) {
        x[i] = tag.ns[i]
      }

      var parent = parser.tags[parser.tags.length - 1] || parser
      if (parser.opt.xmlns && tag.ns !== parent.ns) {
        // remove namespace bindings introduced by tag
        Object.keys(tag.ns).forEach(function (p) {
          var n = tag.ns[p]
          emitNode(parser, 'onclosenamespace', { prefix: p, uri: n })
        })
      }
    }
    if (t === 0) parser.closedRoot = true
    parser.tagName = parser.attribValue = parser.attribName = ''
    parser.attribList.length = 0
    parser.state = S.TEXT
  }

  function parseEntity(parser) {
    var entity = parser.entity
    var entityLC = entity.toLowerCase()
    var num
    var numStr = ''

    if (parser.ENTITIES[entity]) {
      return parser.ENTITIES[entity]
    }
    if (parser.ENTITIES[entityLC]) {
      return parser.ENTITIES[entityLC]
    }
    entity = entityLC
    if (entity.charAt(0) === '#') {
      if (entity.charAt(1) === 'x') {
        entity = entity.slice(2)
        num = parseInt(entity, 16)
        numStr = num.toString(16)
      } else {
        entity = entity.slice(1)
        num = parseInt(entity, 10)
        numStr = num.toString(10)
      }
    }
    entity = entity.replace(/^0+/, '')
    if (
      isNaN(num) ||
      numStr.toLowerCase() !== entity ||
      num < 0 ||
      num > 0x10ffff ||
      !isXmlChar(num)
    ) {
      strictFail(parser, 'Invalid character entity')
      return '&' + parser.entity + ';'
    }

    return String.fromCodePoint(num)
  }

  // Returns true if `num` is a code point that matches the XML `Char`
  // production, false otherwise. Character references that resolve to a
  // character outside this range (e.g. surrogates or restricted control
  // characters) are not well-formed.
  // https://www.w3.org/TR/REC-xml/#NT-Char
  // https://www.w3.org/TR/REC-xml/#wf-Legalchar
  function isXmlChar(num) {
    return (
      num === 0x9 ||
      num === 0xa ||
      num === 0xd ||
      (num >= 0x20 && num <= 0xd7ff) ||
      (num >= 0xe000 && num <= 0xfffd) ||
      (num >= 0x10000 && num <= 0x10ffff)
    )
  }

  function beginWhiteSpace(parser, c) {
    if (c === '<') {
      parser.state = S.OPEN_WAKA
      parser.startTagPosition = parser.position
    } else if (!isWhitespace(c)) {
      // have to process this as a text node.
      // weird, but happens.
      strictFail(parser, 'Non-whitespace before first tag.')
      parser.textNode = c
      parser.state = S.TEXT
    }
  }

  function charAt(chunk, i) {
    var result = ''
    if (i < chunk.length) {
      result = chunk.charAt(i)
    }
    return result
  }

  function write(chunk) {
    var parser = this
    if (this.error) {
      throw this.error
    }
    if (parser.closed) {
      return error(
        parser,
        'Cannot write after close. Assign an onready handler.'
      )
    }
    if (chunk === null) {
      return end(parser)
    }
    if (typeof chunk === 'object') {
      chunk = chunk.toString()
    }
    var i = 0
    var c = ''
    while (true) {
      c = charAt(chunk, i++)
      parser.c = c

      if (!c) {
        break
      }

      if (parser.trackPosition) {
        parser.position++
        if (c === '\n') {
          parser.line++
          parser.column = 0
        } else {
          parser.column++
        }
      }

      switch (parser.state) {
        case S.BEGIN:
          parser.state = S.BEGIN_WHITESPACE
          if (c === '\uFEFF') {
            continue
          }
          beginWhiteSpace(parser, c)
          continue

        case S.BEGIN_WHITESPACE:
          beginWhiteSpace(parser, c)
          continue

        case S.TEXT:
          if (parser.sawRoot && !parser.closedRoot) {
            var starti = i - 1
            while (c && c !== '<' && c !== '&') {
              c = charAt(chunk, i++)
              if (c && parser.trackPosition) {
                parser.position++
                if (c === '\n') {
                  parser.line++
                  parser.column = 0
                } else {
                  parser.column++
                }
              }
            }
            parser.textNode += chunk.substring(starti, i - 1)
          }
          if (
            c === '<' &&
            !(parser.sawRoot && parser.closedRoot && !parser.strict)
          ) {
            parser.state = S.OPEN_WAKA
            parser.startTagPosition = parser.position
          } else {
            if (
              !isWhitespace(c) &&
              (!parser.sawRoot || parser.closedRoot)
            ) {
              strictFail(parser, 'Text data outside of root node.')
            }
            if (c === '&') {
              parser.state = S.TEXT_ENTITY
            } else {
              parser.textNode += c
            }
          }
          continue

        case S.SCRIPT:
          // only non-strict
          if (c === '<') {
            parser.state = S.SCRIPT_ENDING
          } else {
            parser.script += c
          }
          continue

        case S.SCRIPT_ENDING:
          if (c === '/') {
            parser.state = S.CLOSE_TAG
          } else {
            parser.script += '<' + c
            parser.state = S.SCRIPT
          }
          continue

        case S.OPEN_WAKA:
          // either a /, ?, !, or text is coming next.
          if (c === '!') {
            parser.state = S.SGML_DECL
            parser.sgmlDecl = ''
          } else if (isWhitespace(c)) {
            // wait for it...
          } else if (isMatch(nameStart, c)) {
            parser.state = S.OPEN_TAG
            parser.tagName = c
          } else if (c === '/') {
            parser.state = S.CLOSE_TAG
            parser.tagName = ''
          } else if (c === '?') {
            parser.state = S.PROC_INST
            parser.procInstName = parser.procInstBody = ''
          } else {
            strictFail(parser, 'Unencoded <')
            // if there was some whitespace, then add that in.
            if (parser.startTagPosition + 1 < parser.position) {
              var pad = parser.position - parser.startTagPosition
              c = new Array(pad).join(' ') + c
            }
            parser.textNode += '<' + c
            parser.state = S.TEXT
          }
          continue

        case S.SGML_DECL:
          if (parser.sgmlDecl + c === '--') {
            parser.state = S.COMMENT
            parser.comment = ''
            parser.sgmlDecl = ''
            continue
          }

          if (
            parser.doctype &&
            parser.doctype !== true &&
            parser.sgmlDecl
          ) {
            parser.state = S.DOCTYPE_DTD
            parser.doctype += '<!' + parser.sgmlDecl + c
            parser.sgmlDecl = ''
          } else if (CDATAre.test(parser.sgmlDecl + c)) {
            emitNode(parser, 'onopencdata')
            parser.state = S.CDATA
            parser.sgmlDecl = ''
            parser.cdata = ''
          } else if (DOCTYPEre.test(parser.sgmlDecl + c)) {
            parser.state = S.DOCTYPE
            if (parser.doctype || parser.sawRoot) {
              strictFail(
                parser,
                'Inappropriately located doctype declaration'
              )
            }
            parser.doctype = ''
            parser.sgmlDecl = ''
          } else if (c === '>') {
            emitNode(parser, 'onsgmldeclaration', parser.sgmlDecl)
            parser.sgmlDecl = ''
            parser.state = S.TEXT
          } else if (isQuote(c)) {
            parser.state = S.SGML_DECL_QUOTED
            parser.sgmlDecl += c
          } else {
            parser.sgmlDecl += c
          }
          continue

        case S.SGML_DECL_QUOTED:
          if (c === parser.q) {
            parser.state = S.SGML_DECL
            parser.q = ''
          }
          parser.sgmlDecl += c
          continue

        case S.DOCTYPE:
          if (c === '>') {
            parser.state = S.TEXT
            emitNode(parser, 'ondoctype', parser.doctype)
            parser.doctype = true // just remember that we saw it.
          } else {
            parser.doctype += c
            if (c === '[') {
              parser.state = S.DOCTYPE_DTD
            } else if (isQuote(c)) {
              parser.state = S.DOCTYPE_QUOTED
              parser.q = c
            }
          }
          continue

        case S.DOCTYPE_QUOTED:
          parser.doctype += c
          if (c === parser.q) {
            parser.q = ''
            parser.state = S.DOCTYPE
          }
          continue

        case S.DOCTYPE_DTD:
          if (c === ']') {
            parser.doctype += c
            parser.state = S.DOCTYPE
          } else if (c === '<') {
            parser.state = S.OPEN_WAKA
            parser.startTagPosition = parser.position
          } else if (isQuote(c)) {
            parser.doctype += c
            parser.state = S.DOCTYPE_DTD_QUOTED
            parser.q = c
          } else {
            parser.doctype += c
          }
          continue

        case S.DOCTYPE_DTD_QUOTED:
          parser.doctype += c
          if (c === parser.q) {
            parser.state = S.DOCTYPE_DTD
            parser.q = ''
          }
          continue

        case S.COMMENT:
          if (c === '-') {
            parser.state = S.COMMENT_ENDING
          } else {
            parser.comment += c
          }
          continue

        case S.COMMENT_ENDING:
          if (c === '-') {
            parser.state = S.COMMENT_ENDED
            parser.comment = textopts(parser.opt, parser.comment)
            if (parser.comment) {
              emitNode(parser, 'oncomment', parser.comment)
            }
            parser.comment = ''
          } else {
            parser.comment += '-' + c
            parser.state = S.COMMENT
          }
          continue

        case S.COMMENT_ENDED:
          if (c !== '>') {
            strictFail(parser, 'Malformed comment')
            // allow <!-- blah -- bloo --> in non-strict mode,
            // which is a comment of " blah -- bloo "
            parser.comment += '--' + c
            parser.state = S.COMMENT
          } else if (parser.doctype && parser.doctype !== true) {
            parser.state = S.DOCTYPE_DTD
          } else {
            parser.state = S.TEXT
          }
          continue

        case S.CDATA:
          var starti = i - 1
          while (c && c !== ']') {
            c = charAt(chunk, i++)
            if (c && parser.trackPosition) {
              parser.position++
              if (c === '\n') {
                parser.line++
                parser.column = 0
              } else {
                parser.column++
              }
            }
          }
          parser.cdata += chunk.substring(starti, i - 1)
          if (c === ']') {
            parser.state = S.CDATA_ENDING
          }
          continue

        case S.CDATA_ENDING:
          if (c === ']') {
            parser.state = S.CDATA_ENDING_2
          } else {
            parser.cdata += ']' + c
            parser.state = S.CDATA
          }
          continue

        case S.CDATA_ENDING_2:
          if (c === '>') {
            if (parser.cdata) {
              emitNode(parser, 'oncdata', parser.cdata)
            }
            emitNode(parser, 'onclosecdata')
            parser.cdata = ''
            parser.state = S.TEXT
          } else if (c === ']') {
            parser.cdata += ']'
          } else {
            parser.cdata += ']]' + c
            parser.state = S.CDATA
          }
          continue

        case S.PROC_INST:
          if (c === '?') {
            parser.state = S.PROC_INST_ENDING
          } else if (isWhitespace(c)) {
            parser.state = S.PROC_INST_BODY
          } else {
            parser.procInstName += c
          }
          continue

        case S.PROC_INST_BODY:
          if (!parser.procInstBody && isWhitespace(c)) {
            continue
          } else if (c === '?') {
            parser.state = S.PROC_INST_ENDING
          } else {
            parser.procInstBody += c
          }
          continue

        case S.PROC_INST_ENDING:
          if (c === '>') {
            const procInstEndData = {
              name: parser.procInstName,
              body: parser.procInstBody,
            }
            validateXmlDeclarationEncoding(parser, procInstEndData)
            emitNode(parser, 'onprocessinginstruction', procInstEndData)
            parser.procInstName = parser.procInstBody = ''
            parser.state = S.TEXT
          } else {
            parser.procInstBody += '?' + c
            parser.state = S.PROC_INST_BODY
          }
          continue

        case S.OPEN_TAG:
          if (isMatch(nameBody, c)) {
            parser.tagName += c
          } else {
            newTag(parser)
            if (c === '>') {
              openTag(parser)
            } else if (c === '/') {
              parser.state = S.OPEN_TAG_SLASH
            } else {
              if (!isWhitespace(c)) {
                strictFail(parser, 'Invalid character in tag name')
              }
              parser.state = S.ATTRIB
            }
          }
          continue

        case S.OPEN_TAG_SLASH:
          if (c === '>') {
            openTag(parser, true)
            closeTag(parser)
          } else {
            strictFail(
              parser,
              'Forward-slash in opening tag not followed by >'
            )
            parser.state = S.ATTRIB
          }
          continue

        case S.ATTRIB:
          // haven't read the attribute name yet.
          if (isWhitespace(c)) {
            continue
          } else if (c === '>') {
            openTag(parser)
          } else if (c === '/') {
            parser.state = S.OPEN_TAG_SLASH
          } else if (isMatch(nameStart, c)) {
            parser.attribName = c
            parser.attribValue = ''
            parser.state = S.ATTRIB_NAME
          } else {
            strictFail(parser, 'Invalid attribute name')
          }
          continue

        case S.ATTRIB_NAME:
          if (c === '=') {
            parser.state = S.ATTRIB_VALUE
          } else if (c === '>') {
            strictFail(parser, 'Attribute without value')
            parser.attribValue = parser.attribName
            attrib(parser)
            openTag(parser)
          } else if (isWhitespace(c)) {
            parser.state = S.ATTRIB_NAME_SAW_WHITE
          } else if (isMatch(nameBody, c)) {
            parser.attribName += c
          } else {
            strictFail(parser, 'Invalid attribute name')
          }
          continue

        case S.ATTRIB_NAME_SAW_WHITE:
          if (c === '=') {
            parser.state = S.ATTRIB_VALUE
          } else if (isWhitespace(c)) {
            continue
          } else {
            strictFail(parser, 'Attribute without value')
            parser.tag.attributes[parser.attribName] = ''
            parser.attribValue = ''
            emitNode(parser, 'onattribute', {
              name: parser.attribName,
              value: '',
            })
            parser.attribName = ''
            if (c === '>') {
              openTag(parser)
            } else if (isMatch(nameStart, c)) {
              parser.attribName = c
              parser.state = S.ATTRIB_NAME
            } else {
              strictFail(parser, 'Invalid attribute name')
              parser.state = S.ATTRIB
            }
          }
          continue

        case S.ATTRIB_VALUE:
          if (isWhitespace(c)) {
            continue
          } else if (isQuote(c)) {
            parser.q = c
            parser.state = S.ATTRIB_VALUE_QUOTED
          } else {
            if (!parser.opt.unquotedAttributeValues) {
              error(parser, 'Unquoted attribute value')
            }
            parser.state = S.ATTRIB_VALUE_UNQUOTED
            parser.attribValue = c
          }
          continue

        case S.ATTRIB_VALUE_QUOTED:
          if (c !== parser.q) {
            if (c === '&') {
              parser.state = S.ATTRIB_VALUE_ENTITY_Q
            } else {
              parser.attribValue += c
            }
            continue
          }
          attrib(parser)
          parser.q = ''
          parser.state = S.ATTRIB_VALUE_CLOSED
          continue

        case S.ATTRIB_VALUE_CLOSED:
          if (isWhitespace(c)) {
            parser.state = S.ATTRIB
          } else if (c === '>') {
            openTag(parser)
          } else if (c === '/') {
            parser.state = S.OPEN_TAG_SLASH
          } else if (isMatch(nameStart, c)) {
            strictFail(parser, 'No whitespace between attributes')
            parser.attribName = c
            parser.attribValue = ''
            parser.state = S.ATTRIB_NAME
          } else {
            strictFail(parser, 'Invalid attribute name')
          }
          continue

        case S.ATTRIB_VALUE_UNQUOTED:
          if (!isAttribEnd(c)) {
            if (c === '&') {
              parser.state = S.ATTRIB_VALUE_ENTITY_U
            } else {
              parser.attribValue += c
            }
            continue
          }
          attrib(parser)
          if (c === '>') {
            openTag(parser)
          } else {
            parser.state = S.ATTRIB
          }
          continue

        case S.CLOSE_TAG:
          if (!parser.tagName) {
            if (isWhitespace(c)) {
              continue
            } else if (notMatch(nameStart, c)) {
              if (parser.script) {
                parser.script += '</' + c
                parser.state = S.SCRIPT
              } else {
                strictFail(parser, 'Invalid tagname in closing tag.')
              }
            } else {
              parser.tagName = c
            }
          } else if (c === '>') {
            closeTag(parser)
          } else if (isMatch(nameBody, c)) {
            parser.tagName += c
          } else if (parser.script) {
            parser.script += '</' + parser.tagName + c
            parser.tagName = ''
            parser.state = S.SCRIPT
          } else {
            if (!isWhitespace(c)) {
              strictFail(parser, 'Invalid tagname in closing tag')
            }
            parser.state = S.CLOSE_TAG_SAW_WHITE
          }
          continue

        case S.CLOSE_TAG_SAW_WHITE:
          if (isWhitespace(c)) {
            continue
          }
          if (c === '>') {
            closeTag(parser)
          } else {
            strictFail(parser, 'Invalid characters in closing tag')
          }
          continue

        case S.TEXT_ENTITY:
        case S.ATTRIB_VALUE_ENTITY_Q:
        case S.ATTRIB_VALUE_ENTITY_U:
          var returnState
          var buffer
          switch (parser.state) {
            case S.TEXT_ENTITY:
              returnState = S.TEXT
              buffer = 'textNode'
              break

            case S.ATTRIB_VALUE_ENTITY_Q:
              returnState = S.ATTRIB_VALUE_QUOTED
              buffer = 'attribValue'
              break

            case S.ATTRIB_VALUE_ENTITY_U:
              returnState = S.ATTRIB_VALUE_UNQUOTED
              buffer = 'attribValue'
              break
          }

          if (c === ';') {
            var parsedEntity = parseEntity(parser)
            if (
              parser.opt.unparsedEntities &&
              !Object.values(sax.XML_ENTITIES).includes(parsedEntity)
            ) {
              if ((parser.entityCount += 1) > parser.opt.maxEntityCount) {
                error(
                  parser,
                  'Parsed entity count exceeds max entity count'
                )
              }

              if ((parser.entityDepth += 1) > parser.opt.maxEntityDepth) {
                error(
                  parser,
                  'Parsed entity depth exceeds max entity depth'
                )
              }

              parser.entity = ''
              parser.state = returnState
              parser.write(parsedEntity)
              parser.entityDepth -= 1
            } else {
              parser[buffer] += parsedEntity
              parser.entity = ''
              parser.state = returnState
            }
          } else if (
            isMatch(parser.entity.length ? entityBody : entityStart, c)
          ) {
            parser.entity += c
          } else {
            strictFail(parser, 'Invalid character in entity name')
            parser[buffer] += '&' + parser.entity + c
            parser.entity = ''
            parser.state = returnState
          }

          continue

        default: /* istanbul ignore next */ {
          throw new Error(parser, 'Unknown state: ' + parser.state)
        }
      }
    } // while

    if (parser.position >= parser.bufferCheckPosition) {
      checkBufferLength(parser)
    }
    return parser
  }

  /*! http://mths.be/fromcodepoint v0.1.0 by @mathias */
  /* istanbul ignore next */
  if (!String.fromCodePoint) {
    ;(function () {
      var stringFromCharCode = String.fromCharCode
      var floor = Math.floor
      var fromCodePoint = function () {
        var MAX_SIZE = 0x4000
        var codeUnits = []
        var highSurrogate
        var lowSurrogate
        var index = -1
        var length = arguments.length
        if (!length) {
          return ''
        }
        var result = ''
        while (++index < length) {
          var codePoint = Number(arguments[index])
          if (
            !isFinite(codePoint) || // `NaN`, `+Infinity`, or `-Infinity`
            codePoint < 0 || // not a valid Unicode code point
            codePoint > 0x10ffff || // not a valid Unicode code point
            floor(codePoint) !== codePoint // not an integer
          ) {
            throw RangeError('Invalid code point: ' + codePoint)
          }
          if (codePoint <= 0xffff) {
            // BMP code point
            codeUnits.push(codePoint)
          } else {
            // Astral code point; split in surrogate halves
            // http://mathiasbynens.be/notes/javascript-encoding#surrogate-formulae
            codePoint -= 0x10000
            highSurrogate = (codePoint >> 10) + 0xd800
            lowSurrogate = (codePoint % 0x400) + 0xdc00
            codeUnits.push(highSurrogate, lowSurrogate)
          }
          if (index + 1 === length || codeUnits.length > MAX_SIZE) {
            result += stringFromCharCode.apply(null, codeUnits)
            codeUnits.length = 0
          }
        }
        return result
      }
      /* istanbul ignore next */
      if (Object.defineProperty) {
        Object.defineProperty(String, 'fromCodePoint', {
          value: fromCodePoint,
          configurable: true,
          writable: true,
        })
      } else {
        String.fromCodePoint = fromCodePoint
      }
    })()
  }
})(typeof exports === 'undefined' ? (this.sax = {}) : exports)
</script><script>
const $=id=>document.getElementById(id),symbols={
 edit:'M14 5l5 5M4 20l5-1L21 7l-5-5L4 14z',
 copy:'M9 9h12v12H9zM15 6V3H3v12h3',
 trash:'M3 6h18M9 6V3h6v3M6 6l1 15h10l1-15M10 10v7m4-7v7',
 check:'M4 12l5 5L20 6',
 arrows:'M3 7h17l-4-4m5 14H4l4 4',
 warehouse:'M2 21V8l10-5 10 5v13H2zM6 21V10h12v11M6 14h12M6 17h12',
 motion:'M2 12h4l3-8 5 16 3-8h5',
 tune:'M3 7h5m4 0h9M3 17h10m4 0h4M8 5h4v4H8zM13 15h4v4h-4z',db:'M3 6a9 3 0 1 0 18 0 9 3 0 1 0-18 0v12a9 3 0 0 0 18 0V6M3 12a9 3 0 0 0 18 0',down:'M12 3v12m-5-5 5 5 5-5M4 15v5h16v-5',box:'M12 2 22 7v10l-10 5-10-5V7zM2 7l10 5 10-5M12 12v10M7 4.5l10 5',scan:'M8 3H3v5m13-5h5v5M3 16v5h5m8 0h5v-5M7 8v8m4-8v8m3-8v8m3-8v8',info:'M12 2a10 10 0 1 0 0 20 10 10 0 1 0 0-20M12 11v5m0-9v.5',plus:'M12 4v16M4 12h16',list:'M3 4h18v16H3zM3 9h18M3 14h18M9 9v11',date:'M3 5h18v16H3zM3 10h18M8 3v4m8-4v4',clock:'M12 2a10 10 0 1 0 0 20 10 10 0 1 0 0-20M12 6v6l4 2',file:'M5 2h10l5 5v15H5zM9 11l7 7m0-7-7 7'};
function icon(i){return '<svg viewBox="0 0 24 24" stroke="currentColor" stroke-width="1.8" fill="none" stroke-linecap="round" stroke-linejoin="round"><path d="'+symbols[i]+'"/></svg>'}
document.querySelectorAll('[data-i]').forEach(a=>a.outerHTML=icon(a.dataset.i))
const whRows=[],translations=[],opRows=[],opHeaders='Week|Date|Shift|SAP No|Name|MPN No|Qty|Unit|Net Price|Receiver|BM No.|Location|COST CENTER|Delivery by|Amount|Remark'.split('|'),opGroups=['KS','VK','Toolroom and Lab'],users={},esc=v=>String(v??'').replaceAll('&','&amp;').replaceAll('<','&lt;').replaceAll('>','&gt;').replaceAll('"','&quot;'),opts=a=>a.map(x=>'<option>'+esc(x)+'</option>').join('')
let pc='',extra=[],parts=new Map,people=new Map,timer
let wh,raw,groups,headers,vn=new Map(),drafts={},opExtra=[],whExtra=[],opPeople=people,whPeople=new Map()
function addVN(map,key,value){if(!key||!value)return;let list=map.get(key)||[];if(!list.includes(value))list.push(value);map.set(key,list)}
for(let [id,v] of translations)addVN(vn,id,v)
function storageMenu(){popup('Dữ liệu trên máy','<p>Đã lưu '+opExtra.length+' dòng Optimain và '+whExtra.length+' dòng WH trong handover.db. Sao lưu trước khi đổi máy hoặc thay file cơ sở dữ liệu.</p><button class="primary" onclick="backup()">Tải bản sao JSON</button><label>Khôi phục từ bản sao<input type="file" accept=".json" onchange="restore(this.files[0])"></label>')}
const norm=x=>String(x??'').trim().normalize('NFC').replace(/\s+/g,' ').toLowerCase(),key=x=>norm(x).replace(/[ ._-]/g,'')
let dept,personal,storeDB,state={},rev=0,writing=false,seedData
const labels=['Vật tư','Người nhận','Vietnamese · Remarks','COST CENTER']
function setup(){
 parts=new Map(state.material||seedData[0])
 people=opPeople=whPeople=new Map(seedData[1].map(([n,l,c])=>[norm(n),[n,l,c]]))
 for(let [n,l,c] of state.receivers||[])people.set(norm(n),[n,l,c])
 personal=new Map((state.individual||[]).map(([n,c])=>[norm(n),[n,c]]))
 dept=new Map([...seedData[2],...(state.department||[])].map(([n,c])=>[norm(n),[n,c]]))
 if(state.vietnamese)vn=new Map(state.vietnamese)
 opExtra=state.op||[];whExtra=state.wh||[]
}
function lists(){
 $('names').innerHTML=opts([...new Set([...people.values(),...personal.values()].map(v=>v[0]))])
 places.innerHTML=opts([...new Set(['KS','VK','TROOM','LAB',...[...dept.values()].map(v=>v[0]),...[...people.values()].map(v=>v[1])].filter(Boolean))])
 centers.innerHTML=opts([...new Set(['5244041000','5244042000',...[...dept.values(),...personal.values()].map(v=>v[1]),...[...people.values()].map(v=>v[2])].filter(Boolean))])
}
function lookup(){
 let id=sap.value.trim();if(wh)mapVN()
 let [n,m,u]=parts.get(id)||[];if(actionMode&&id===String(actionMode.row[3])){const r=actionMode.row;n=r[4];m=r[5];u=r[7]}
 part.value=n||'';mpn.value=m||'';unit.value=['PC','CAR','ROL','M','PAK'].includes(u)?u:cfg.defaultUnit
 sap.setCustomValidity(n||!id?'':'Không tìm thấy mã SAP trong Database')
 let hits=[];if(id.length>=3&&!n)for(let k of parts.keys()){if(k.startsWith(id))hits.push(k);if(hits.length===15)break}
 codes.innerHTML=opts(hits)
}
function receiver(){loc.value=people.get(norm(rec.value))?.[1]||'';costLookup()}
function costLookup(){
 let n=norm(rec.value),l=norm(loc.value),pair=people.get(n),direct=personal.get(n)?.[1],linked=pair&&norm(pair[1])===l?pair[2]:'',d=dept.get(l)?.[1]
 cost.value=direct||d||linked||''
 costSource.textContent=direct?'Receiver':d?'Dept':linked?'Receiver':'Nhập tay'
}
function identity(){
 let known=Object.hasOwn(users,pc);by.value=known?users[pc]:localStorage.getItem('handover.by.'+pc)||''
 by.readOnly=known;by.required=true;by.placeholder='Nhập người giao'
 user.textContent=pc||'Chọn tài khoản';avatar.textContent=by.value[0]||'?'
}
function account(){
 popup('Người giao vật tư','<p>'+esc(pc?'Tài khoản đang dùng · '+pc:'Chọn tài khoản người giao.')+'</p>'+Object.entries(users).map(([k,v])=>'<button style="margin:12px 0;width:100%" data-pc="'+k+'" onclick="pick(this.dataset.pc)">'+esc(k)+' · '+esc(v)+'</button>').join('')+'<button onclick="pick(\'\')">Nhập tên khác</button>')
}
function pick(id){pc=id;identity();modal.close();if(!pc)by.focus()}
const defaults={begin1:'06:00',begin2:'14:30',finish2:'23:00',defaultUnit:'PC',rule:'first',firstTab:'op',operators:[['','Người giao 1','#f4b183'],['','Người giao 2','#ffffff']]}
let cfg=defaults,logs=[],busy=false
const auth={'X-Handover':location.pathname.split('/')[1],'Content-Type':'application/json'}
async function api(path,payload){
 const res=await fetch('/'+path,{cache:'no-store',headers:auth,...(payload?{method:'POST',body:JSON.stringify(payload)}:{})})
 let result=await res.json();if(!res.ok)throw Error(result.error||'Không kết nối được handover.db');return result
}
async function commit(change,activity){
 if(writing)throw Error('Đang ghi dữ liệu.')
 writing=true;document.querySelector('main').inert=true
 try{
 let res=await api('save',{change,rev,activity:activity||'Cập nhật dữ liệu'})
 state={...state,...change,rev:res.rev};rev=res.rev
 }finally{writing=false;document.querySelector('main').inert=false}
}
function loadCfg(){
 cfg=state.settings||defaults
 for(let id of Object.keys(users))delete users[id]
 for(let [id,n] of cfg.operators)if(id)users[id]=n
}
function styleIndex(r){return cfg.operators.findIndex(x=>norm(x[1])===norm(r[wh?10:13]))}
function paint(r){return cfg.operators[styleIndex(r)]?.[2]||'#ffffff'}
function rowStyle(r){let i=styleIndex(r);return i<0?0:2+i}
function styledXML(xml){
 let fills=cfg.operators.map(t=>'<fill><patternFill patternType="solid"><fgColor rgb="FF'+t[2].slice(1).toUpperCase()+'"/></patternFill></fill>').join('')
 let styles=cfg.operators.map((t,i)=>'<xf xfId="0" fillId="'+(i+3)+'" fontId="0" applyFill="1"/>').join('')
 return xml.replace('<fills count="3">','<fills count="'+(3+cfg.operators.length)+'">').replace('</fills>',fills+'</fills>').replace('<cellXfs count="2">','<cellXfs count="'+(2+cfg.operators.length)+'">').replace('</cellXfs>',styles+'</cellXfs>')
}
async function boot(){
 try{
 let init=await api('data');pc=init.user;state=init.data;rev=state.rev;seedData=init.seed;vn=new Map(init.translations)
 if(init.operators?.length&&validCfg({...defaults,operators:init.operators}))defaults.operators=init.operators;loadCfg();setup();time();setInterval(time,15000);tab(cfg.firstTab==='wh');installUX();document.querySelector('main').inert=false;$('loading').remove();sap.focus()
 }catch(e){$('loading').textContent='Kiểm tra Handover.py và handover.db. '+e.message}
}
function operatorRow(id,name,color){
 let r=document.createElement('div');r.className='flex operator'
 r.innerHTML='<label>Tài khoản PC<input placeholder="Tùy chọn" maxlength="64"></label><label>Delivery by<input required maxlength="60"></label><label>Màu nền<input type="color"></label><button type="button" class="plain" onclick="this.parentElement.remove()">Bỏ</button>'
 r.querySelectorAll('input').forEach((v,i)=>v.value=[id,name,color][i]);$('operators').append(r)
}
function showCfg(c){
 for(let k of Object.keys(defaults))if(k!=='operators')$(k).value=c[k]
 $('operators').replaceChildren();c.operators.forEach(x=>operatorRow(...x))
}
function validCfg(c){
 if(!c||!Array.isArray(c.operators)||!c.operators.length)return false
 if(![c.begin1,c.begin2,c.finish2].every(t=>/^([01]\d|2[0-3]):[0-5]\d$/.test(t))||!(c.begin1<c.begin2&&c.begin2<c.finish2))return false
 let ids=new Set(),names=new Set()
 for(let [id,n,color] of c.operators){
 if(typeof n!=='string'||!n.trim()||typeof id!=='string'||id&&!/^[A-Z0-9._-]+$/.test(id)||!/^#[0-9a-f]{6}$/i.test(color)||id&&ids.has(id)||names.has(norm(n)))return false
 ids.add(id);names.add(norm(n))}
 return ['PC','ROL','M','PAK','CAR'].includes(c.defaultUnit)&&['op','wh'].includes(c.firstTab)&&['qty','first'].includes(c.rule)
}
$('optionsForm').onsubmit=async e=>{
 e.preventDefault();let c={}
 for(let k of Object.keys(defaults))if(k!=='operators')c[k]=$(k).value
 c.operators=[...$('operators').children].map(r=>{let a=[...r.querySelectorAll('input')].map(i=>i.value.trim());a[0]=a[0].toUpperCase();return a})
 if(!validCfg(c))return alert('Kiểm tra thứ tự giờ ca, tên và mã tài khoản. Không được trùng tên hoặc tài khoản.')
 try{await commit({settings:c},'Lưu cài đặt');loadCfg();identity();time();if(!sap.value)unit.value=cfg.defaultUnit;draw();msg('Đã lưu cài đặt');refreshLogs()}catch(err){alert(err.message)}
}
function stats(){$('totals').textContent=parts.size.toLocaleString('vi-VN')+' vật tư · '+vn.size+' mô tả SAP · '+people.size+' người nhận'}
function settings(on){
 if(busy)return
 $('prefs').hidden=!on;$('work').hidden=on;$('settingsBtn').className=on?'primary':''
 $('bmAction').hidden=on;$('exportBtn').hidden=on
 ot.className=!on&&!wh?'primary':'';wt.className=!on&&wh?'primary':''
 if(on){showCfg(cfg);stats();schema();progress(0,'Chờ chọn file');refreshLogs()}
}
async function refreshLogs(){
 try{logs=await api('logs');$('events').innerHTML=logs.map(r=>'<tr>'+r.map(v=>'<td>'+esc(v)+'</td>').join('')+'</tr>').join('')||'<tr><td colspan="4">Chưa có sự kiện</td></tr>'}catch(e){msg(e.message)}
}
async function logResult(status,message){try{await api('log',{status,message})}catch(e){msg(e.message)}}
async function downloadLogs(){let rows=await api('logs?all=1'),a=document.createElement('a');a.href=URL.createObjectURL(new Blob(['\ufeff'+rows.map(r=>r.join(' · ')).join('\r\n')],{type:'text/plain'}));a.download='Handover-log.txt';a.click();setTimeout(()=>URL.revokeObjectURL(a.href),30000)}
function progress(v,s){$('meter').value=v;$('pct').textContent=v+'%';$('feedback').textContent=s}
async function readDb(){
 let f=$('file').files[0],p=$('type').selectedIndex
 if(!f)return progress(0,'Chọn file .xlsx trước.')
 if(busy)return
 busy=true;let controls=document.querySelectorAll('.top button,#importBtn,#type,#file,#optionsForm button');controls.forEach(c=>c.disabled=true)
 let info=labels[p]+' · '+f.name
 try{
 progress(5,'Đang mở file…')
 let {change,description}=await loadExcel(f,p,(v,s)=>progress(v,s))
 progress(90,description)
 if(!confirm(info+' — '+description+'. Cập nhật cho cả hai tab?')){progress(0,'Đã hủy. Dữ liệu chưa thay đổi.');await logResult('Đã hủy',info);return}
 progress(95,'Đang lưu SQLite…');await commit(change,info+' · '+description)
 setup();extra=wh?whExtra:opExtra;lists();lookup();receiver();drafts={};stats();progress(100,'Đã lưu · '+description)
 }catch(e){progress(0,'Chưa cập nhật · '+e.message);await logResult('Lỗi',info+' · '+e.message)}
 finally{busy=false;controls.forEach(c=>c.disabled=false);refreshLogs()}
}
function years(){return [...new Set(all().map(r=>String(r[0]).split('/')[1]))].sort().reverse()}
function weeks(y=$('yearFilter').value){return [...new Set(all().map(r=>r[0]))].filter(w=>!y||w.endsWith('/'+y)).sort((a,b)=>parseInt(b.split('/')[1])-parseInt(a.split('/')[1])||parseInt(b)-parseInt(a))}
function yearChange(){week.innerHTML='<option value="">Tất cả tuần</option>'+opts(weeks());draw()}
function chooseYear(y,w){$(y).innerHTML=opts(years());$(y).value=$('yearFilter').value||(week.value||weeks()[0]).split('/')[1];$(w).innerHTML=opts(weeks($(y).value));$(w).value=week.value||weeks($(y).value)[0]}
function backup(){
 let url=URL.createObjectURL(new Blob([JSON.stringify({format:'HandoverV1',data:state})],{type:'application/json'})),a=document.createElement('a');a.href=url;a.download='Handover-'+new Date().toISOString().slice(0,10)+'.json';a.click();setTimeout(()=>URL.revokeObjectURL(url),30000)
}
async function restore(file){
 if(!file)return
 try{
 let {format,data}=JSON.parse(await file.text())
 if(format!=='HandoverV1'||!data||typeof data!=='object')throw Error('Sai định dạng')
 let change={}
 for(let [k,n] of Object.entries({op:16,wh:13,material:2,receivers:3,individual:2,department:2,vietnamese:2})){
 let a=data[k]??null
 if(a&&(!Array.isArray(a)||a.some(r=>!Array.isArray(r)||r.length!==n||(['material','vietnamese'].includes(k)&&!Array.isArray(r[1])))))throw Error('Sai cấu trúc '+k)
 change[k]=a
 }
 if(!confirm('Khôi phục '+((change.op?.length||0)+(change.wh?.length||0))+' giao dịch và thay thế dữ liệu hiện tại? App sẽ tải bản sao trước khi thay thế.'))return
 if(data.settings){if(!validCfg(data.settings))throw Error('Cấu hình không hợp lệ');change.settings=data.settings}backup();await commit(change,'Khôi phục bản sao JSON');location.reload()
 }catch(e){alert(e.message)}
}
function mapVN(){
 let list=wh?vn.get(sap.value.trim())||[]:[]
 choice.hidden=!wh||list.length<2;choice.required=!choice.hidden;choice.disabled=choice.hidden
 choice.innerHTML='<option value="">Chọn mô tả</option>'+opts(list)
 note.hidden=!choice.hidden;note.readOnly=list.length===1
 note.value=list.length===1?list[0]:''
 note.placeholder=wh?'Chưa có mô tả · Nhập tay':'Thêm ghi chú'
 remarkOrigin.textContent=!wh?'':list.length===1?'Tự điền':list.length?'Nhiều mô tả':'Nhập tay'
}
function time(now=new Date()){
 const d=new Date(now.toLocaleString('en-US',{timeZone:'Asia/Ho_Chi_Minh'}))
 const minutes=t=>Number(t.slice(0,2))*60+Number(t.slice(3))
 const min=d.getHours()*60+d.getMinutes()
 const shift=min<minutes(cfg.begin1)||min>=minutes(cfg.finish2)?0:min<minutes(cfg.begin2)?1:2
 const date=d.toLocaleDateString('en-GB')
 d.setHours(0,0,0,0);d.setDate(d.getDate()+4-(d.getDay()||7))
 const y=d.getFullYear(),w=Math.ceil(((d-new Date(y,0,1))/86400000+1)/7)+'/'+y
 meta.innerHTML=icon('date')+'Tuần <b>'+w+'</b><i></i>Ngày <b>'+date+'</b>'
 const editStamp=typeof actionMode!=='undefined'&&actionMode?.kind==='edit'?actionMode.row:null
 if(editStamp)meta.innerHTML=icon('date')+'Tuần <b>'+esc(editStamp[0])+'</b><i></i>Ngày <b>'+esc(editStamp[1])+'</b> · Ca '+esc(editStamp[2])
 manualShift.hidden=!!shift||!!editStamp
 if(shift)manualShift.value=''
 const chosen=shift||Number(manualShift.value)
 const hours=shift===1?cfg.begin1+' – '+cfg.begin2:shift===2?cfg.begin2+' – '+cfg.finish2:chosen?'Chọn thủ công':''
 $('shiftNow').innerHTML=icon('clock')+'<b>'+(chosen?'Ca '+chosen:'Ngoài ca')+'</b><span>'+esc(hours)+'</span>'
 return [w,date,chosen]
}
let actionMode=null, page=0, quiet=false
const pageSize=50
function isQuiet(){return quiet||window.matchMedia('(prefers-reduced-motion: reduce)').matches}
function animateUI(node,frames,ms=260){
 if(!node?.animate||isQuiet())return
 node.getAnimations().forEach(a=>a.cancel())
 node.animate(frames,{duration:ms,easing:'cubic-bezier(.2,.75,.22,1)'})
}
function showMotion(){
 document.documentElement.classList.toggle('quiet',quiet)
 const toggle=$('motionToggle')
 toggle.setAttribute('aria-pressed',String(isQuiet()))
 toggle.title=isQuiet()?'Đang giảm chuyển động':'Giảm chuyển động'
 if(isQuiet())$('rig').removeAttribute('style')
}
function toggleMotion(){
 quiet=!quiet;showMotion()
 try{localStorage.setItem('handover.motion',String(quiet))}catch{}
 msg(isQuiet()?'Đang giảm chuyển động':'Đã bật chuyển động')
}
function alignRail(){
 const active=$('prefs').hidden?(wh?wt:ot):$('settingsBtn')
 for(let button of [ot,wt,$('settingsBtn')])button.setAttribute('aria-pressed',String(button===active))
 const indicator=$('indicator')
 indicator.style.width=active.offsetWidth+'px'
 indicator.style.transform='translateX('+active.offsetLeft+'px)'
}
function navigateTo(view){
 if(busy||writing||$(view).getAttribute('aria-pressed')==='true')return
 if(actionMode){if(!confirm('Hủy thay đổi chưa lưu để chuyển tab?'))return;resetEntry()}
 let goSettings=view==='settingsBtn'
 settings(goSettings)
 if(!goSettings)tab(view==='wt')
 alignRail()
 const target=goSettings?$('prefs'):$('work')
 animateUI(target,[{opacity:.55,transform:'translateY(7px)'},{opacity:1,transform:'translateY(0)'}])
 if(!goSettings)sap.focus({preventScroll:true})
}
function installUX(){
 try{quiet=localStorage.getItem('handover.motion')==='true'}catch{}
 showMotion();alignRail()
 window.addEventListener('resize',alignRail)
 document.fonts?.ready.then(alignRail)
 if('ResizeObserver' in window)new ResizeObserver(alignRail).observe($('indicator').parentElement)
 window.matchMedia('(prefers-reduced-motion: reduce)').addEventListener('change',showMotion)
 const stage=$('scene'),rig=$('rig')
 let raf=0
 stage.addEventListener('pointermove',e=>{
  if(e.pointerType!=='mouse'||isQuiet())return
  const r=stage.getBoundingClientRect(),x=(e.clientX-r.left)/r.width-.5,y=(e.clientY-r.top)/r.height-.5
  cancelAnimationFrame(raf)
  raf=requestAnimationFrame(()=>{rig.style.setProperty('--yaw',(-37+x*30)+'deg');rig.style.setProperty('--pitch',(-27-y*16)+'deg')})
 })
 stage.addEventListener('pointerleave',()=>{cancelAnimationFrame(raf);rig.removeAttribute('style')})
 document.addEventListener('keydown',e=>{
  if(e.defaultPrevented||modal.open||writing||!$('prefs').hidden)return
  if(e.key==='F2'){e.preventDefault();sap.focus();sap.select()}
  if((e.ctrlKey||e.metaKey)&&e.key.toLowerCase()==='k'){e.preventDefault();$('search').focus();$('search').select()}
  if(e.key==='Escape'&&actionMode){e.preventDefault();resetEntry()}
 })
}
function rowTools(index,r){
 const label=esc(r[3]+' · '+r[wh?8:9])
 return '<td class="rowTools"><div>'+[['edit','Sửa'],['copy','Sao chép'],['trash','Xóa']].map(([op,t])=>'<button type="button" title="'+t+'" aria-label="'+t+' '+label+'" onclick="handleRow(\''+op+'\','+index+')">'+icon(op)+'</button>').join('')+'</div></td>'
}
function rowColor(bg){
 const rgb=[1,3,5].map(i=>parseInt(bg.slice(i,i+2),16)/255).map(x=>x<=.04045?x/12.92:((x+.055)/1.055)**2.4)
 return .2126*rgb[0]+.7152*rgb[1]+.0722*rgb[2]>.18?'#081a24':'white'
}
function draw(nextPage=0){
 const text=norm($('search').value),year=$('yearFilter').value
 const result=all().map((r,i)=>({r,i})).filter(({r})=>(!year||r[0].endsWith('/'+year))&&(!week.value||r[0]===week.value)&&(!locationFilter.value||r[11]===locationFilter.value)&&norm(r.join(' ')).includes(text))
 page=Math.max(0,Math.min(nextPage,Math.ceil(result.length/pageSize)-1))
 const first=page*pageSize,last=Math.min(first+pageSize,result.length)
 count.textContent=result.length+' dòng'
 rows.innerHTML=result.slice(first,last).map(({r,i})=>{
  const bg=paint(r)
  return '<tr style="background:'+bg+';color:'+rowColor(bg)+'">'+rowTools(i,r)+r.map(v=>'<td title="'+esc(v)+'">'+esc(v)+'</td>').join('')+'</tr>'
 }).join('')||'<tr class="emptyRow"><td class="emptyCell" colspan="'+(headers.length+1)+'"><div>'+icon('box')+(extra.length?'Không có dòng phù hợp':'Chưa có giao dịch')+'<small>'+(extra.length?'Thử thay đổi bộ lọc hoặc từ khóa.':'Nhập mã SAP để bắt đầu bàn giao.')+'</small></div></td></tr>'
 $('status').textContent='Đã lưu trên máy · '+extra.length+' giao dịch'
 $('pager').hidden=result.length<=pageSize
 $('paging').textContent=(result.length?first+1:0)+'–'+last+' / '+result.length
 $('prevPage').disabled=!page;$('nextPage').disabled=last>=result.length
 $('historyScroll').scrollTop=0
}
function renderMode(){
 const mode=actionMode?.kind,editing=mode==='edit',copying=mode==='copy'
 $('saveNext').hidden=!copying
 $('formTitle').textContent=editing?'Sửa dòng bàn giao':copying?'Sao chép dòng':'Nhập vật tư'
 $('submitEntry').innerHTML=icon(editing?'check':'plus')+(editing?'Lưu thay đổi':copying?'Lưu dòng mới':'Thêm dòng')
 $('resetLabel').textContent=mode?'Hủy':'Nhập lại'
 $('formTag').textContent=wh?'WH':'Optimain Transfer'
 $('modeInfo').hidden=!mode
 if(mode){
  const row=actionMode.row
  $('modeInfo').textContent=editing?'Dòng gốc · '+row[3]+' · '+row[1]+' · Ca '+row[2]+' · '+row[wh?8:9]:'Giữ người nhận, vị trí và COST CENTER. Nhập mã SAP và số lượng mới.'
 }
 $('hint').textContent=editing?(wh?'Giữ ngày, ca và người giao của dòng gốc.':'Đổi SAP sẽ xóa BM và giá cũ. Đổi Qty sẽ tính lại Amount.'):copying?'Dòng mới dùng ngày và ca hiện tại. Dòng gốc được giữ nguyên.':wh?'Remarks tự điền theo SAP No từ sheet Vietnamese.':'Dùng Điền BM No. & giá để cập nhật các dòng đã lưu theo tuần.'
 $('user').disabled=editing;$('bmAction').disabled=!!mode
}
function resetEntry(){
 actionMode=null;entry.reset();manualShift.value='';time();identity();lookup();receiver();renderMode();sap.focus()
}
function handleRow(kind,index){
 const r=extra[index]
 if(!r||writing||busy)return
 if(kind==='trash'){
  if(actionMode)return msg('Hãy lưu hoặc hủy thao tác hiện tại trước khi xóa.')
  popup('Xóa dòng bàn giao?', '<p>'+esc(r[1])+' · Ca '+esc(r[2])+' · '+esc(r[wh?8:9])+'</p><p><b>'+esc(r[3])+' · '+esc(r[4])+'</b><br>'+esc(r[6])+' '+esc(r[7])+' · '+esc(r[11])+'</p><p>Thao tác này không thể hoàn tác.</p><div class="actions flex"><button autofocus class="push" onclick="modal.close()">Hủy</button><button class="danger" id="removeRow">Xóa dòng</button></div>')
  $('removeRow').onclick=()=>deleteRow(index,r)
  return
 }
 if((actionMode||sap.value||rec.value||note.value)&&!confirm('Thay nội dung đang nhập bằng dòng đã chọn?'))return
 actionMode={kind,index,row:r}
 sap.value=r[3];lookup();q.value=r[6];unit.value=r[7]
 rec.value=r[wh?8:9];loc.value=r[11];cost.value=r[12];costSource.textContent='Đã lưu'
 if(kind==='edit'){by.value=r[wh?10:13];by.readOnly=true}else{identity();if(!by.value)by.value=r[wh?10:13]}
 if(!wh)note.value=r[15]||''
 else if(!choice.hidden&&r[9]){
  if(![...choice.options].some(o=>o.value===r[9]))choice.add(new Option(r[9],r[9]))
  choice.value=r[9]
 }else if(choice.hidden&&r[9])note.value=r[9]
 renderMode();time()
 $('entry').scrollIntoView({block:'center',behavior:isQuiet()?'instant':'smooth'})
 const target=kind==='copy'?sap:q;target.focus({preventScroll:true});target.select()
 animateUI($('modeInfo'),[{opacity:0,transform:'translateY(-5px)'},{opacity:1,transform:'none'}])
}
async function writeRows(next,message){
 await commit({[wh?'wh':'op']:next},message)
 if(wh)whExtra=next;else opExtra=next
 extra=next
}
async function deleteRow(index,source){
 if(writing||extra[index]!==source)return
 const next=extra.slice();next.splice(index,1)
 try{
  await writeRows(next,'Xóa '+(wh?'WH':'Optimain')+' · '+source[3]+' × '+source[6]+' · '+source[1]+' · '+source[wh?8:9])
  modal.close();redrawSaved();msg('Đã xóa dòng '+source[3])
 }catch(e){alert(e.message)}
}
function redrawSaved(){
 const old=[week.value,locationFilter.value,$('search').value,page]
 filters()
 if(weeks().includes(old[0]))week.value=old[0]
 if(extra.some(r=>r[11]===old[1]))locationFilter.value=old[1]
 $('search').value=old[2];draw(old[3])
}
function makeRow(isWH,values,original){
 let {stamp,id,name,mpn,qty,unit,receiver,by,location,cost,remark}=values
 const base=[...(original?original.slice(0,3):stamp),id,name,mpn,qty,unit]
 if(isWH)return [...base,receiver,remark,original?original[10]:by,location,cost]
 const keep=original&&String(original[3])===id
 const price=keep?original[8]:'',bm=keep?original[10]:''
 const amount=price!==''&&price!=null&&Number.isFinite(+price)?Number(price)*qty:''
 return [...base,price,receiver,bm,location.toUpperCase(),cost,original?original[13]:by,amount,remark]
}
entry.onsubmit=async e=>{
 e.preventDefault()
 if(writing)return
 const editing=actionMode?.kind==='edit',copying=actionMode?.kind==='copy'
 const old=editing?actionMode.row:null
 if(editing&&extra[actionMode.index]!==old)return alert('Dòng đã thay đổi. Hãy hủy và chọn lại.')
 if(!part.value||!by.value.trim())return msg('Kiểm tra mã SAP và người giao.')
 let stamp=time()
 if(!editing&&!stamp[2])return msg('Ngoài giờ làm việc. Hãy chọn ca để lưu.')
 if(![rec,loc,cost].every(a=>a.value.trim()))return msg('Kiểm tra thông tin người nhận')
 const row=makeRow(wh,{stamp,id:sap.value.trim(),name:part.value,mpn:mpn.value,qty:+q.value,unit:unit.value,receiver:rec.value.trim(),by:by.value.trim(),location:loc.value.trim(),cost:cost.value.trim(),remark:wh&&!choice.hidden?choice.value:note.value},old)
 const next=extra.slice()
 if(editing)next[actionMode.index]=row;else next.unshift(row)
 const op=editing?'Sửa':copying?'Sao chép':'Thêm'
 const prev=actionMode?.row
 try{await writeRows(next,op+' '+(wh?'WH':'Optimain')+' · '+(prev?prev[3]+' × '+prev[6]+' → ':'')+row[3]+' × '+row[6]+' · '+by.value)}catch(err){return alert(err.message)}
 if(!editing&&!Object.hasOwn(users,pc))try{localStorage.setItem('handover.by.'+pc,by.value.trim())}catch{}
 if(editing)redrawSaved();else{$('yearFilter').value='';filters();$('historyScroll').scrollLeft=0}
 const again=copying&&e.submitter===$('saveNext')
 resetEntry()
 if(again){
  actionMode={kind:'copy',index:0,row}
  rec.value=row[wh?8:9];loc.value=row[11];cost.value=row[12];by.value=row[wh?10:13]
  costSource.textContent='Đã lưu';q.value=1;manualShift.value=String(stamp[2]);renderMode();time();sap.focus()
 }
 if(!editing)animateUI(rows.firstElementChild,[{opacity:.25,transform:'translateY(-4px)'},{opacity:1,transform:'none'}])
 animateUI($('scene'),[{transform:'translateY(0)'},{transform:'translateY(-5px)'},{transform:'translateY(0)'}],350)
 msg((editing?'Đã sửa ':copying?'Đã lưu dòng mới ':'Đã thêm ')+row[3]+' · '+row[6]+' '+row[7])
}
function all(){return extra.concat(raw)}
function filters(){let y=$('yearFilter'),previous=y.value;y.innerHTML='<option value="">Tất cả năm</option>'+opts(years());y.value=years().includes(previous)?previous:'';week.innerHTML='<option value="">Tất cả tuần</option>'+opts(weeks());locationFilter.innerHTML='<option value="">Tất cả vị trí</option>'+opts([...new Set(all().map(r=>r[11]))]);$('search').value='';draw()}
function msg(m){toast.textContent=m;clearTimeout(timer);timer=setTimeout(()=>toast.textContent='',3800)}
sap.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();if(sap.reportValidity()){q.focus();q.select()}}}
function popup(title,body){modal.innerHTML='<div class="flex"><h2>'+title+'</h2><button class="plain push" aria-label="Đóng" onclick="modal.close()">✕</button></div>'+body;modal.showModal()}
function report(){if(!all().length)return msg('Chưa có giao dịch để xuất.');popup('Xuất Excel theo tuần','<label>Năm<select id="exportYear" onchange="changeExportYear()"></select></label><label>Tuần bàn giao<select id="wk" onchange="summarize()">'+opts(weeks())+'</select></label><p>'+(wh?'Toàn bộ vị trí trong một sheet WH.':'File gồm 3 sheet. Toolroom và Lab dùng chung một sheet.')+'</p><div id="summary"></div><div class="actions flex"><button class="plain push" onclick="modal.close()">Hủy</button><button id="download" class="primary" onclick="save()">'+icon('down')+'Tải Excel</button></div>');chooseYear('exportYear','wk');summarize()}
function changeExportYear(){wk.innerHTML=opts(weeks($('exportYear').value));summarize()}
function changeBMYear(){$('bmWeek').innerHTML=opts(weeks($('bmYear').value));clearPlan()}
function summarize(){let a=all().filter(r=>r[0]==wk.value),bad=a.filter(r=>!groups.includes(routeOf(r[11])));if(wh){summary.innerHTML="WH · "+a.length+" dòng";return}summary.innerHTML=groups.map(g=>'<div class="line flex">'+icon('file')+'<b>'+g+'</b><span class="push qty">'+a.filter(r=>routeOf(r[11])==g).length+' dòng</span></div>').join('')+(bad.length?'<p>Chọn sheet cho '+bad.length+' dòng có Location khác</p>'+bad.map((r,i)=>'<label>'+esc(r[3]+' · '+r[11])+'<select class="route"><option value="">Chọn sheet</option>'+opts(groups)+'</select></label>').join(''):'')}
function tab(next){
 if(next===wh)return
 if(wh!==undefined)drafts[wh]=[sap.value,rec.value,unit.value,q.value,loc.value,cost.value,note.value,choice.value]
 wh=next;raw=wh?whRows:opRows;groups=wh?['WH']:opGroups;extra=wh?whExtra:opExtra;people=wh?whPeople:opPeople
 headers=wh?'Week|Date|Shift|SAP No|Name|MPN No|Qty|Unit|Reciever|Remarks|Delivery by|Local to|COST CENTER'.split('|'):opHeaders
 document.body.classList.toggle('wh',wh);ot.className=wh?'':'primary';wt.className=wh?'primary':''
 localLabel.textContent=wh?'Local to':'Location';remarkLabel.textContent=wh?'Remarks':'Remark'
 hint.textContent=wh?'Remarks tự điền theo SAP No từ sheet Vietnamese.':'Dùng nút Điền BM No. & giá để cập nhật các dòng đã lưu theo tuần.'
 heads.innerHTML='<tr><th>Thao tác</th>'+headers.map(h=>'<th>'+h+'</th>').join('')+'</tr>';lists();identity();filters();
 let d=drafts[wh]||['','',cfg.defaultUnit,1]
 ;[sap.value,rec.value,unit.value,q.value]=d;mapVN();lookup();unit.value=d[2];receiver()
 renderMode();if(d.length>4){loc.value=d[4];cost.value=d[5];if(!note.readOnly)note.value=d[6];choice.value=d[7]}
}
function schema(){$('schemaText').textContent=[
 'All spare parts · Material, Material Description, MPN, BUn. Thay thế danh mục vật tư.',
 'Receiver · Receiver, Location và COST CENTER (tùy chọn). Cập nhật theo tên cho cả hai tab.',
 'Vietnamese · SAP No., Vietnamese. Thay thế danh mục mô tả WH.',
 'CostCenter · Receiver hoặc Dept và COST CENTER. Có thể thêm Location. Mã riêng theo Receiver được ưu tiên. Chỉ cập nhật các mã có trong file.'
][$('type').selectedIndex];$('feedback').textContent='';$('file').value=''}
function parse(xml,onopen,onclose,ontext){
 const parser=sax.parser(true,{position:false})
 parser.onopentag=t=>onopen(t.name.split(':').pop(),t.attributes)
 parser.onclosetag=t=>onclose?.(t.split(':').pop())
 parser.ontext=parser.oncdata=t=>ontext?.(t)
 parser.write(xml).close()
}
function routeOf(x){let s=key(x);return ['troom','toolroom','lab','toolroomandlab','laboratory'].includes(s)?'Toolroom and Lab':['ks','vk'].includes(s)?s.toUpperCase():x}
function sumBook(){return {items:new Map(),units:new Map(),total:0,incomplete:0}}
function rounded(n){return Math.round(n*1e8)/1e8}
function putQty(book,id,qty,unit){
 id=String(id).trim();unit=String(unit||'').trim().toUpperCase()
 const item=book.items.get(id)||{n:0,units:new Set(),missing:false}
 book.items.set(id,item)
 if(unit)item.units.add(unit)
 if(qty==null||String(qty).trim()===''||!Number.isFinite(+qty)){item.missing=true;book.incomplete++;return}
 item.n=rounded(item.n+Number(qty));book.total=rounded(book.total+Number(qty))
 if(unit)book.units.set(unit,rounded((book.units.get(unit)||0)+Number(qty)))
}
function unitsText(b){return [...b.units].map(([u,q])=>q+' '+u).join(' · ')||'Không có cột đơn vị'}
function compareSAP(rows,w,pr){
 if(!pr?.book)return null
 const app=sumBook()
 for(const r of rows)if(r[0]===w)putQty(app,r[3],r[6],r[7])
 const sources=[pr].map(s=>{
 let book=s.book,onlySource=0,onlyApp=0,diff=0,unknown=0,ok=0
 let lines=[...new Set([...app.items.keys(),...book.items.keys()])].sort().map(id=>{
 let a=app.items.get(id),b=book.items.get(id),ua=a?[...a.units].join(', '):'',ub=b?[...b.units].join(', '):''
 let issue=a?.missing||b?.missing||a?.units.size>1||b?.units.size>1||(ua&&ub&&ua!==ub)
 let gap=issue?'':rounded((b?.n||0)-(a?.n||0)),state
 if(!a){state='Chỉ có ở '+s.label;onlySource++}
 else if(!b){state='Chỉ có ở Optimain';onlyApp++}
 else if(issue){state='Cần kiểm tra';unknown++}
 else if(gap!==0){state='Lệch số lượng';diff++}
 else{state='Khớp';ok++}
 if(issue)state+=a?.missing||b?.missing?' · Thiếu Qty':' · Khác đơn vị'
 return [id,a?a.missing?'?':a.n:'—',ua,b?b.missing?'?':b.n:'—',ub,gap,state]
 })
 let bad=lines.filter(x=>x[6]!=='Khớp')
 return {book,onlySource,onlyApp,diff,unknown,ok,lines,bad,label:s.label,name:s.name,gap:book.incomplete||app.incomplete?'':rounded(book.total-app.total)}
 })
 return {w,app,sources}
}
const fmtQ=x=>typeof x==='number'?x.toLocaleString('vi-VN',{maximumFractionDigits:8}):x
const signed=x=>x===''?'—':(x>0?'+':'')+fmtQ(x)
function compareHeaders(s){return ['SAP No','Optimain','ĐVT app',s.label,'ĐVT file','File − app','Kết quả']}
function drawCompare(c){
 const ids=new Set(c.sources.flatMap(s=>s.bad.map(r=>r[0])))
 const summary=ids.size?ids.size+' mã SAP cần kiểm tra':'Khớp tất cả mã SAP và số lượng'
 let html='<div class="auditBox"><div class="flex"><b role="alert" style="color:'+(ids.size?'#a44110':'#12634e')+'">'+summary+' · Tuần '+esc(c.w)+'</b><button class="push" type="button" onclick="exportComparison()">Tải Excel đối chiếu</button></div>'
 html+='<p>Optimain · '+c.app.items.size+' mã SAP · Tổng Qty '+fmtQ(c.app.total)+' · '+esc(unitsText(c.app))+'</p>'
 for(let s of c.sources){
 html+='<div class="auditFile"><b>'+esc(s.label)+' · '+(s.bad.length?s.bad.length+' mã cần kiểm tra':'Khớp hoàn toàn')+'</b><p>'+esc(s.name)+'<br>'+s.book.items.size+' mã SAP · Tổng Qty '+fmtQ(s.book.total)+' · Chênh '+signed(s.gap)+'<br>'+esc(unitsText(s.book))+'</p>'
 html+='<small>'+s.ok+' khớp · '+s.onlyApp+' chỉ ở Optimain · '+s.onlySource+' chỉ ở file · '+s.diff+' lệch Qty · '+s.unknown+' cần xác minh thêm</small>'
 if(s.book.incomplete)html+='<p>'+s.book.incomplete+' dòng thiếu hoặc sai Qty. Tổng chỉ gồm số hợp lệ.</p>'
 if(s.bad.length)html+='<div class="scroll" style="max-height:240px"><table><thead><tr>'+compareHeaders(s).map(t=>'<th>'+esc(t)+'</th>').join('')+'</tr></thead><tbody>'+s.bad.map(r=>'<tr>'+r.map((v,j)=>'<td>'+esc(j===5?signed(v):fmtQ(v))+'</td>').join('')+'</tr>').join('')+'</tbody></table></div>'
 html+='</div>'
 }
 return html+'<small>Chênh = Qty file − Qty Optimain. Dấu + là file nhiều hơn. Dấu — là không có mã hoặc không thể so sánh. History dùng trị tuyệt đối của Qty loại 201. Tổng khác đơn vị chỉ dùng để kiểm tra số liệu.</small></div>'
}
let currentComparison=null
function comparisonSheets(c){
 let summary=[['Optimain',c.app.items.size,c.app.total,'','','','','','',unitsText(c.app),'Tuần '+c.w]]
 const sheets=[{title:'Tổng hợp',head:['Nguồn','Số SAP','Tổng Qty','File − app','Khớp','Chỉ ở app','Chỉ ở file','Lệch Qty','Cần kiểm tra','Chi tiết đơn vị','Tên file / Tuần'],rows:summary,widths:[24,13,15,15,13,14,14,14,18,58,65]}]
 for(let s of c.sources){
 summary.push([s.label,s.book.items.size,s.book.total,s.gap,s.ok,s.onlyApp,s.onlySource,s.diff,s.unknown,unitsText(s.book)+(s.book.incomplete?' · Thiếu Qty ở '+s.book.incomplete+' dòng':''),s.name])
 sheets.push({title:s.label,head:compareHeaders(s),rows:[...s.bad,...s.lines.filter(r=>r[6]==='Khớp')],widths:[20,16,16,20,16,16,49]})
 }
 return sheets
}
function exportComparison(){
 if(!currentComparison)return
 const a=document.createElement('a')
 a.download='Doi-chieu-History-'+currentComparison.w.replace('/','-')+'.xlsx'
 a.href=URL.createObjectURL(makeComparisonExcel(comparisonSheets(currentComparison)))
 a.click();setTimeout(()=>URL.revokeObjectURL(a.href),30000)
}
function makeComparisonExcel(sheets){
let groups=sheets.map(s=>s.title),buckets=sheets.map(s=>s.rows)
let ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main',rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.',files={}
files['[Content_Types].xml']='<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'+['workbook','styles',...groups.map((_,i)=>'worksheets/sheet'+(i+1))].map((k,i)=>'<Override PartName="/xl/'+k+'.xml" ContentType="'+mime+(i>1?'worksheet':i?'styles':'sheet.main')+'+xml"/>').join('')+'</Types>'
function relationships(arr){return '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+arr.map(([t,path],i)=>'<Relationship Id="r'+i+'" Type="'+rel+'/'+t+'" Target="'+path+'.xml"/>').join('')+'</Relationships>'}
files['_rels/.rels']=relationships([['officeDocument','xl/workbook']]);files['xl/_rels/workbook.xml.rels']=relationships([...groups.map((_,i)=>['worksheet','worksheets/sheet'+(i+1)]),['styles','styles']])
files['xl/workbook.xml']='<workbook xmlns="'+ns+'" xmlns:r="'+rel+'"><sheets>'+groups.map((g,i)=>'<sheet name="'+g+'" sheetId="'+(i+1)+'" r:id="r'+i+'"/>').join('')+'</sheets></workbook>'
files['xl/styles.xml']='<styleSheet xmlns="'+ns+'"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF92D050"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf xfId="0"/><xf xfId="0" fillId="2" fontId="1" applyFill="1" applyFont="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
buckets.forEach((bucket,i)=>files['xl/worksheets/sheet'+(i+1)+'.xml']='<worksheet xmlns="'+ns+'"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" state="frozen"/></sheetView></sheetViews><cols>'+sheets[i].widths.map((w,j)=>'<col min="'+(j+1)+'" max="'+(j+1)+'" width="'+w+'" customWidth="1"/>').join('')+'</cols><sheetData>'+[sheets[i].head,...bucket].map((r,k)=>'<row r="'+(k+1)+'">'+r.map((v,j)=>'<c r="'+String.fromCharCode(65+j)+(k+1)+'" s="'+(k?0:1)+'" '+(typeof v=='number'?'t="n"><v>'+v+'</v>':'t="inlineStr"><is><t>'+esc(v)+'</t></is>')+'</c>').join('')+'</row>').join('')+'</sheetData><autoFilter ref="A1:'+String.fromCharCode(64+sheets[i].head.length)+''+(bucket.length+1)+'"/></worksheet>')
return zip(files)}
function collectSource(p){
 const book=p===5?sumBook():null
 let ucol
 const data=new Map();let cols,invalid=0,total=0
 function read(row){
 if(!cols){
 let h=Object.keys(row),want=p===4?['material|sapno|sap','equipment|bmno']:['material|sapno|sap','movementtype','amtinloccur','qtyinunitofentry']
 let k=want.map(a=>h.find(i=>a.split('|').includes(key(row[i]))))
 if(k.every(Boolean)){cols=k;ucol=h.find(i=>['unit','unitofentry','uom'].includes(key(row[i])))}
 return
 }
 let [id,x,amt,qty]=cols.map(k=>row[k]||'')
 if(!id||p===5&&Number(x)!==201)return
 let value=x
 if(p===5){
 putQty(book,id,qty?Math.abs(Number(qty)):null,row[ucol])
 if(!amt||!qty||!Number(qty)||!Number.isFinite(Number(amt))||!Number.isFinite(Number(qty))){invalid++;return}
 value={price:Number(amt)/Number(qty),qty:Math.abs(Number(qty))}
 }
 if(!x){invalid++;return}
 if(!data.has(id))data.set(id,[])
 data.get(id).push(value);total++
 }
 function result(){
 if(!cols)throw Error(p===4?'Không tìm thấy MATERIAL và EQUIPMENT có dữ liệu.':'Không có dòng 201 hợp lệ. Kiểm tra Material, Movement Type, Amt.in loc.cur. và Qty in unit of entry.')
 return book?{data,total,invalid,book,label:'History 201'}:{data,total,invalid}
 }
 return {read,result}
}
function calculate(rows,w,bm,prices,mode,overwrite){
 let positions=new Map(),details=[],updated=0,missing=0
 const next=rows.map(r=>{
 if(r[0]!==w)return r
 let id=String(r[3]).trim(),i=positions.get(id)||0;positions.set(id,i+1)
 let b=bm?.data.get(id)||[],v=prices?.data.get(id)||[],val=b.length===1?b[0]:b[i],a=r.slice(),warnings=[]
 if(bm){
 if(!val)warnings.push(b.length?'Hết BM':'Thiếu BM')
 else if(overwrite||!a[10])a[10]=val
 else if(String(a[10])!==val)warnings.push('Giữ BM cũ')
 }
 if(prices){
 let selected=mode==='qty'?v.find(t=>t.qty===Math.abs(+a[6]))||v[0]:v[0]
 if(!selected)warnings.push('Thiếu giá 201')
 else if(overwrite||a[8]===''||a[8]==null)a[8]=selected.price
 else if(+a[8]!==selected.price)warnings.push('Giữ giá cũ')
 if(new Set(v.map(t=>t.price)).size>1)warnings.push('Nhiều giá')
 }
 if(a[8]!==''&&a[8]!=null&&Number.isFinite(+a[8]))a[14]=+a[8]*Number(a[6])
 if((bm&&!val)||(prices&&!v.length))missing++
 if([8,10,14].some(j=>r[j]!==a[j]))updated++
 details.push([details.length+1,id,a[6],a[10],a[8],a[14],warnings.join(' · ')])
 return a
 })
 return {next,details,updated,missing}
}
let proposal=null
function clearPlan(){proposal=null;currentComparison=null;$('applyBM').disabled=true;$('reviewBM').innerHTML=''}
function openBM(){
 if(!all().length)return msg('Cần có dòng Optimain trước khi điền BM và giá.')
 popup('Điền BM No. và đơn giá',`<div id="mapping" onchange="clearPlan()">
 <label>Năm<select id="bmYear" onchange="changeBMYear()"></select></label><label>Tuần bàn giao<select id="bmWeek">${opts(weeks())}</select></label>
 <div class="pair"><label>BM No. · Materials used in repairs<input type="file" id="repairFile" accept=".xlsx"></label><label>Net Price · History<input type="file" id="priceFile" accept=".xlsx"></label></div>
 <p>Chọn file đúng tuần. Chỉ đối chiếu Optimain với History, cộng |Qty| của các dòng 201 theo SAP trên toàn bộ file. File sửa chữa chỉ dùng để điền BM No. App ghép BM theo thứ tự từ trên xuống trong toàn bộ lịch sử của tuần, kể cả các dòng đang bị ẩn bởi bộ lọc.</p>
 <label>Khi có nhiều dòng 201 cho một SAP<select id="priceRule"><option value="first">Lấy dòng 201 hợp lệ đầu tiên</option><option value="qty">Ưu tiên dòng có số lượng khớp, sau đó lấy dòng đầu tiên</option></select></label>
 <label class="flex"><input type="checkbox" id="overwriteBM" style="width:16px;height:16px;margin:0">Cập nhật cả BM và giá đã có nếu tìm thấy dữ liệu mới</label>
 </div><div id="reviewBM"></div><div class="actions flex"><button class="plain" onclick="modal.close()">Hủy</button><button class="push" id="checkBM" onclick="reviewMapping()">Xem trước</button><button class="primary" id="applyBM" disabled onclick="applyMapping()">Lưu thay đổi</button></div>`)
 chooseYear('bmYear','bmWeek');$('priceRule').value=cfg.rule;clearPlan()
}
async function reviewMapping(){
 const b=$('repairFile').files[0],h=$('priceFile').files[0],out=$('reviewBM'),btn=$('checkBM'),panel=$('mapping')
 clearPlan()
 if(!b&&!h)return out.textContent='Chọn ít nhất một file Excel.'
 panel.inert=true;btn.disabled=true;out.textContent=h?'Đang đối chiếu History…':'Đang đọc mã BM…'
 try{
 let bm=b?await loadExcel(b,4):null,pr=h?await loadExcel(h,5):null
 if(!out.isConnected||!modal.open)return
 proposal=calculate(opExtra,$('bmWeek').value,bm,pr,$('priceRule').value,$('overwriteBM').checked)
 if(pr)pr.name=h.name
 currentComparison=proposal.comparison=compareSAP(opExtra,$('bmWeek').value,pr)
 let {updated,missing,details}=proposal
 let fmt=v=>typeof v==='number'?v.toLocaleString('vi-VN',{maximumFractionDigits:6}):v
 out.innerHTML='<b>'+updated+' dòng thay đổi · '+missing+' dòng thiếu dữ liệu nguồn</b><p>'+(bm?bm.total+' dòng BM. ':'')+(pr?pr.total+' dòng 201 hợp lệ. '+pr.invalid+' dòng 201 không tính được giá.':'')+'</p><div class="scroll" style="max-height:245px"><table><thead><tr>'+['STT','SAP No','Qty','BM No.','Net Price','Amount','Ghi chú'].map(v=>'<th>'+v+'</th>').join('')+'</tr></thead><tbody>'+details.map(r=>'<tr>'+r.map((v,j)=>'<td title="'+esc(v)+'">'+esc(j===4||j===5?fmt(v):v)+'</td>').join('')+'</tr>').join('')+'</tbody></table></div>'
 if(currentComparison)out.insertAdjacentHTML('afterbegin',drawCompare(currentComparison))
 $('applyBM').disabled=!updated
 out.scrollIntoView({block:'start'})
 }catch(e){out.textContent=e.message}finally{panel.inert=false;btn.disabled=false}
}
async function applyMapping(){
 if(!proposal||!proposal.updated||writing)return
 let plan=proposal
 try{await commit({op:plan.next},'BM và giá · '+$('bmWeek').value+' · '+plan.updated+' dòng · '+(plan.comparison?'History 201 · '+plan.comparison.sources[0].bad.length+' mã cần kiểm tra':'Chỉ điền BM')+' · '+[$('repairFile').files[0]?.name,$('priceFile').files[0]?.name].filter(Boolean).join(' + '));opExtra=extra=plan.next;proposal=null;modal.close();draw()
 currentComparison=plan.comparison
 if(!currentComparison)return msg('Đã cập nhật BM No. cho '+plan.updated+' dòng Optimain')
 popup('Đã cập nhật '+plan.updated+' dòng Optimain',drawCompare(currentComparison)+'<div class="actions flex"><button class="primary push" onclick="modal.close()">Đóng</button></div>')}
 catch(e){alert(e.message)}
}

async function loadExcel(f,p,tick=()=>{}){
 const src=p>=4?collectSource(p):null
 let buf=await f.arrayBuffer(),v=new DataView(buf),u=i=>v.getUint16(i,true),l=i=>v.getUint32(i,true),str=b=>new TextDecoder().decode(b),files=Object.create(null),end=buf.byteLength-22
 while(end>0&&l(end)!=0x06054b50)end--
 if(!end||end<0)throw Error('Cần file Excel .xlsx')
 for(let i=l(end+16);i<end&&l(i)==0x02014b50;i+=46+u(i+28)+u(i+30)+u(i+32)){let j=l(i+42),b=j+30+u(j+26)+u(j+28);files[str(buf.slice(i+46,i+46+u(i+28)))]=[b,l(i+20),u(i+10)]}
 async function xml(path){let [b,n,m]=files[path],a=buf.slice(b,b+n);return m?await new Response(new Blob([a]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).text():str(a)}
 tick(18,'Đang đọc danh sách sheet…');await new Promise(ok=>setTimeout(ok,10));let sheets=[],rels=new Map,ss=[],val='',reading=false
 parse(await xml('xl/workbook.xml'),(t,a)=>{if(t=='sheet')sheets.push(a)})
 parse(await xml('xl/_rels/workbook.xml.rels'),(t,a)=>{if(t=='Relationship')rels.set(a.Id,a.Target)})
 let wanted=[['allspareparts','material','database'],['receiver','reciever','ngườinhận'],['vietnamese'],['costcenter','costcentre'],['materialsusedinrepairs'],['sheet1','history']][p]
 let sheet=sheets.find(s=>wanted.includes(key(s.name)))||(sheets.length===1?sheets[0]:null)
 if(!sheet)throw Error('Không tìm thấy sheet phù hợp. Có thể dùng file chỉ chứa một sheet.')
 let path=rels.get(sheet['r:id'])
 tick(32,'Đang đọc chuỗi văn bản…');await new Promise(ok=>setTimeout(ok,10));if(files['xl/sharedStrings.xml'])parse(await xml('xl/sharedStrings.xml'),t=>{if(t=='si')val='';if(t=='t')reading=true},t=>{if(t=='t')reading=false;if(t=='si')ss.push(val)},s=>{if(reading)val+=s})
 let row,cell,cols,idx=0,db=new Map,recMap=new Map,ind=new Map,dep=new Map,skipped=0
 function insert(m,k,v){let id=norm(k);if(m.has(id)&&JSON.stringify(m.get(id).slice(1))!==JSON.stringify(v.slice(1)))throw Error('Dòng '+idx+' trùng khóa nhưng khác dữ liệu · '+k);m.set(id,v)}
 function consume(){if(src)return src.read(row);
 if(!Object.values(row).some(Boolean))return
 if(!cols){
 let find=names=>Object.keys(row).find(k=>names.split('|').includes(key(row[k])))
 cols=['sapno|sap|material','name|materialdescription|description','mpn|mpnno','unit|bun|baseunit','receiver|reciever|ngườinhận','location|localto|vịtrí','costcenter|costcentre','dept|department|bộphận','vietnamese'].map(find)
 let [id,n,m,u,r,l,c,d,v]=cols
 if(![id&&n&&m,r&&(l||c),id&&v,c&&(r||d||l)][p])throw Error('Thiếu cột. Kiểm tra tiêu đề ở dòng đầu tiên.')
 return}
 let [id,n,m,u,r,l,c,d,v]=cols.map(k=>row[k]||'')
 if(p===0){if(id&&n)db.set(id,[n,m,u]);else skipped++;return}
 if(p===2){if(id&&v)addVN(db,id,v);else skipped++;return}
 if(!d&&!r)d=l
 if(!r&&!d){skipped++;return}
 if(p===3&&!c)throw Error('Thiếu COST CENTER ở dòng '+idx)
 if(r){
 if(l||d)insert(recMap,r,[r,l||d,''])
 if(c)insert(ind,r,[r,c])
 if(!c&&!l&&!d)skipped++
 }else if(d&&c)insert(dep,d,[d,c])
 }
 tick(55,'Đang giải nén dữ liệu…');let content=await xml(path.startsWith('/')?path.slice(1):'xl/'+path)
 tick(70,'Đang kiểm tra mã và cột…');await new Promise(ok=>setTimeout(ok,10));parse(content,(t,a)=>{
 if(t==='row'){row={};idx=+a.r||idx+1}
 if(t==='c'){cell=a;val=''}
 if(t==='v'||t==='t')reading=true
 },t=>{
 if(t==='v'||t==='t')reading=false
 if(t==='c'&&cell?.r)row[cell.r.replace(/\d/g,'')]=String(cell.t==='e'?'':cell.t==='s'?ss[+val]??'':val).trim()
 if(t==='row')consume()
 },s=>{if(reading)val+=s})
 if(src)return src.result()
 let change={}
 if(db.size)change[p===0?'material':'vietnamese']=[...db]
 for(let [name,map] of Object.entries({receivers:recMap,individual:ind,department:dep})){
 if(!map.size)continue
 let old=new Map((state[name]||[]).map(x=>[norm(x[0]),x]));change[name]=[...new Map([...old,...map]).values()]
 }
 if(!Object.keys(change).length)throw Error('Không có dòng hợp lệ.')
 return {change,description:[db.size&&db.size+' mã SAP',recMap.size&&recMap.size+' vị trí người nhận',ind.size&&ind.size+' mã theo người nhận',dep.size&&dep.size+' mã theo phòng ban',skipped&&skipped+' dòng bỏ qua'].filter(Boolean).join(' · ')}
}
function zip(files){
let blocks=[],directory=[],offset=0,size=0,enc=new TextEncoder()
function bytes(...nums){return new Uint8Array(nums.flatMap(([v,n])=>Array.from({length:n},(_,i)=>(v>>>(i*8))&255)))}
for(let [name,value] of Object.entries(files)){let data=enc.encode(value),key=enc.encode(name),crc=-1;for(let c of data){crc^=c;for(let i=0;i<8;i++)crc=crc&1?(crc>>>1)^0xedb88320:crc>>>1}
let fields=[[20,2],[0,4],[0,2],[33,2],[~crc,4],[data.length,4],[data.length,4],[key.length,2],[0,2]],local=bytes([0x04034b50,4],...fields),central=bytes([0x02014b50,4],[20,2],...fields,[0,4],[0,4],[0,2],[offset,4]);blocks.push(local,key,data);directory.push(central,key);offset+=local.length+key.length+data.length;size+=central.length+key.length}
let n=directory.length/2;return new Blob([...blocks,...directory,bytes([0x06054b50,4],[0,4],[n,2],[n,2],[size,4],[offset,4],[0,2])],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})}
function save(){
let ns='http://schemas.openxmlformats.org/spreadsheetml/2006/main',rel='http://schemas.openxmlformats.org/officeDocument/2006/relationships',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.',files={},a=all().filter(r=>r[0]==wk.value),routes=[...document.querySelectorAll('.route')],buckets=groups.map(()=>[])
if(routes.some(x=>!x.value))return alert('Chọn sheet cho từng vị trí khác.');if(wh)buckets[0]=a;else for(let r of a)buckets[groups.indexOf(groups.includes(routeOf(r[11]))?routeOf(r[11]):routes.shift().value)].push(r)
files['[Content_Types].xml']='<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'+['workbook','styles',...groups.map((_,i)=>'worksheets/sheet'+(i+1))].map((k,i)=>'<Override PartName="/xl/'+k+'.xml" ContentType="'+mime+(i>1?'worksheet':i?'styles':'sheet.main')+'+xml"/>').join('')+'</Types>'
function relationships(arr){return '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'+arr.map(([t,path],i)=>'<Relationship Id="r'+i+'" Type="'+rel+'/'+t+'" Target="'+path+'.xml"/>').join('')+'</Relationships>'}
files['_rels/.rels']=relationships([['officeDocument','xl/workbook']]);files['xl/_rels/workbook.xml.rels']=relationships([...groups.map((_,i)=>['worksheet','worksheets/sheet'+(i+1)]),['styles','styles']])
files['xl/workbook.xml']='<workbook xmlns="'+ns+'" xmlns:r="'+rel+'"><sheets>'+groups.map((g,i)=>'<sheet name="'+g+'" sheetId="'+(i+1)+'" r:id="r'+i+'"/>').join('')+'</sheets></workbook>'
files['xl/styles.xml']='<styleSheet xmlns="'+ns+'"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF92D050"/></patternFill></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf xfId="0"/><xf xfId="0" fillId="2" fontId="1" applyFill="1" applyFont="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>'
files['xl/styles.xml']=styledXML(files['xl/styles.xml']);buckets.forEach((bucket,i)=>files['xl/worksheets/sheet'+(i+1)+'.xml']='<worksheet xmlns="'+ns+'"><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" state="frozen"/></sheetView></sheetViews><cols>'+(wh?[14,16,10,16,48,35,9,10,17,38,16,15,20]:[14,16,10,16,48,35,9,10,16,17,14,14,20,16,16,32]).map((w,j)=>'<col min="'+(j+1)+'" max="'+(j+1)+'" width="'+w+'" customWidth="1"/>').join('')+'</cols><sheetData>'+[headers,...bucket].map((r,k)=>'<row r="'+(k+1)+'">'+r.map((v,j)=>'<c r="'+String.fromCharCode(65+j)+(k+1)+'" s="'+(k?rowStyle(r):1)+'" '+(!wh&&k&&j===14&&typeof r[8]==='number'?'t="n"><f>I'+(k+1)+'*G'+(k+1)+'</f><v>'+v+'</v>':typeof v=='number'?'t="n"><v>'+v+'</v>':'t="inlineStr"><is><t>'+esc(v)+'</t></is>')+'</c>').join('')+'</row>').join('')+'</sheetData><autoFilter ref="A1:'+(wh?'M':'P')+''+(bucket.length+1)+'"/></worksheet>')
let link=document.createElement('a');link.download=(wh?'WH_':'Optimain_')+wk.value.replace('/','_')+'.xlsx';link.href=URL.createObjectURL(zip(files));link.click();logResult('Đã tạo',link.download);setTimeout(()=>URL.revokeObjectURL(link.href),20000);modal.close()}
boot()
</script></html>
"""
if __name__=="__main__":
    start()
