#!/usr/bin/env python3
# Clip Review Studio - universal local web app to review clips, annotate, capture screenshots,
# record video segments, and export Excel. Run:  python clip_review_studio.py  -> http://localhost:8000
import os, re, json, base64, mimetypes, webbrowser, csv as csvmod, io
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import urlparse, parse_qs

APP_NAME = "Clip Review Studio"
BASE = os.path.dirname(os.path.abspath(__file__))
DATA = os.environ.get('CRS_DATA') or BASE            # data root (videos/transcripts/output)
PORT = int(os.environ.get('CRS_PORT', '8000'))
HOST = os.environ.get('CRS_HOST', '127.0.0.1')       # set 0.0.0.0 in Docker
def find_dir(name):
    for c in [os.path.join(DATA, name), os.path.join(BASE, name), os.path.join(os.getcwd(), name)]:
        if os.path.isdir(c): return c
    return os.path.join(DATA, name)
REC   = os.environ.get('CRS_VIDEOS')      or find_dir('ORIGINAL-RECORD')
TRX   = os.environ.get('CRS_TRANSCRIPTS') or find_dir('TRANSCRIPT')
OUT   = os.environ.get('CRS_OUTPUT')      or os.path.join(DATA, 'OUTPUT')
EDITX = os.environ.get('CRS_EDIT')        or os.path.join(DATA, 'EDIT-EXCEL')
os.makedirs(OUT, exist_ok=True); os.makedirs(EDITX, exist_ok=True)
DATE_RE = re.compile(r'^(\d{8})_(.+)\.mp4$', re.I)

def list_days():
    days = {}
    if os.path.isdir(REC):
        for f in sorted(os.listdir(REC)):
            m = DATE_RE.match(f)
            if not m: continue
            d, label = m.group(1), m.group(2); name = f[:-4]
            has_t = os.path.isfile(os.path.join(TRX, name, name + '.csv'))
            days.setdefault(d, []).append({'file': f, 'name': name, 'label': label, 'has_transcript': has_t})
    return dict(sorted(days.items()))

def load_transcript(name):
    p = os.path.join(TRX, name, name + '.csv'); segs = []
    for _ in range(3):
        try:
            with open(p, encoding='utf-8-sig') as fh:
                for r in csvmod.DictReader(fh):
                    try: segs.append({'start': float(r['start']), 'end': float(r['end']),
                                      'speaker': r.get('speaker',''), 'text': r.get('text','')})
                    except Exception: pass
            break
        except FileNotFoundError: break
        except Exception: continue
    return segs

def day_dir(d):
    dd = os.path.join(OUT, d); os.makedirs(os.path.join(dd, 'screenshots'), exist_ok=True); return dd
def caps_file(d, store='manual'):
    day_dir(d); return os.path.join(OUT, d, 'captures.json' if store=='manual' else 'captures_%s.json'%re.sub(r'[^a-z0-9]+','',store.lower()))
def load_caps(d, store='manual'):
    p = caps_file(d, store)
    if os.path.isfile(p):
        try: return json.load(open(p, encoding='utf-8'))
        except Exception: return []
    return []
def save_caps(d, caps, store='manual'): json.dump(caps, open(caps_file(d, store), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
def hms(t): t=int(round(t)); return '%02d-%02d-%02d'%(t//3600,(t%3600)//60,t%60)
def hmsc(t): t=int(round(t)); return '%02d:%02d:%02d'%(t//3600,(t%3600)//60,t%60)
TC_FILE = os.path.join(OUT, 'testcases.json')
def load_tcs():
    if os.path.isfile(TC_FILE):
        try: return json.load(open(TC_FILE, encoding='utf-8'))
        except Exception: return {'ids': []}
    return {'ids': []}
def save_tcs(obj): json.dump(obj, open(TC_FILE,'w',encoding='utf-8'), ensure_ascii=False, indent=1)

def export_excel(d, store='manual'):
    caps = load_caps(d, store); dd = day_dir(d); sfx = '' if store=='manual' else '_'+store
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        from openpyxl.drawing.image import Image as XLImage
        from openpyxl.utils import get_column_letter
    except Exception:
        import csv as c2
        pth = os.path.join(dd, d + sfx + '_review.csv')
        with open(pth,'w',newline='',encoding='utf-8-sig') as f:
            w=c2.writer(f); w.writerow(['Timestamp','Clip','Flow','Scenario','Testcase','System_Name','Description','Comment','Transcript','Screenshot'])
            for r in caps: w.writerow([r.get('time_hms'),r.get('clip'),r.get('flow'),r.get('scenario'),r.get('testcase'),r.get('system'),r.get('description'),r.get('comment'),r.get('transcript'),r.get('shot')])
        return pth,'csv (ติดตั้ง openpyxl pillow เพื่อได้ .xlsx พร้อมรูป)'
    def fk(r):
        try: fl=int(r.get('flow') or 0)
        except Exception: fl=0
        return (fl, str(r.get('scenario') or ''), str(r.get('testcase') or ''), r.get('time',0))
    caps=sorted(caps,key=fk)
    wb=Workbook(); ws=wb.active; ws.title='Review '+d
    heads=['Timestamp','Clip name','Flow','Scenario','Testcase','System_Name','Description','Comment','Transcript','Screenshot']
    HDR=PatternFill('solid',fgColor='1F3864'); WH=Font(name='Tahoma',bold=True,color='FFFFFF',size=11)
    thin=Side(style='thin',color='D9D9D9'); BD=Border(left=thin,right=thin,top=thin,bottom=thin)
    for c,h in enumerate(heads,1):
        cell=ws.cell(1,c,h); cell.font=WH; cell.fill=HDR; cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
    for i,w in enumerate([11,15,7,12,13,15,38,26,42,34],1): ws.column_dimensions[get_column_letter(i)].width=w
    ws.freeze_panes='A2'
    for i,r in enumerate(caps):
        rr=i+2; ws.row_dimensions[rr].height=118
        vals=[r.get('time_hms'),r.get('clip'),r.get('flow'),r.get('scenario'),r.get('testcase'),r.get('system'),r.get('description'),r.get('comment'),r.get('transcript'),r.get('shot')]
        for c,v in enumerate(vals,1):
            cell=ws.cell(rr,c,v); cell.font=Font(name='Tahoma',size=9); cell.alignment=Alignment(wrap_text=True,vertical='top'); cell.border=BD
        shot=os.path.join(dd,'screenshots',r.get('shot','') or '')
        if not os.path.isfile(shot) and r.get('shot') and '__' in r.get('shot'):
            alt=os.path.join(OUT,'screenshots',r['shot'].split('__')[0],r['shot'])
            if os.path.isfile(alt): shot=alt
        if r.get('shot') and os.path.isfile(shot):
            try:
                img=XLImage(shot); img.width=232; img.height=int(232*img.height/img.width); ws.add_image(img,'J%d'%rr)
            except Exception: pass
    pth=os.path.join(dd,d+sfx+'_review.xlsx'); wb.save(pth); return pth,'xlsx'

def parse_xlsx_ids(b64):
    from openpyxl import load_workbook
    raw=base64.b64decode(b64.split(',',1)[1] if ',' in b64 else b64)
    wb=load_workbook(io.BytesIO(raw),read_only=True,data_only=True); ws=wb.active
    rows=list(ws.iter_rows(values_only=True))
    if not rows: return []
    head=[str(x).lower().strip() if x is not None else '' for x in rows[0]]
    col=0
    for key in ['test id','testcase','test case','tcid','id','test_id']:
        if key in head: col=head.index(key); break
    ids=[]
    for r in rows[1:]:
        if col<len(r) and r[col] not in (None,''): ids.append(str(r[col]).strip())
    return ids


def extract_images_by_row(xlsx_path):
    import zipfile, posixpath, xml.etree.ElementTree as ET
    out={}
    try:
        z=zipfile.ZipFile(xlsx_path); names=z.namelist()
        for d in [n for n in names if re.match(r'xl/drawings/drawing\d+\.xml$', n)]:
            rels={}; relp='xl/drawings/_rels/'+posixpath.basename(d)+'.rels'
            if relp in names:
                for rel in ET.fromstring(z.read(relp)): rels[rel.get('Id')]=rel.get('Target')
            root=ET.fromstring(z.read(d))
            ns={'xdr':'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing','a':'http://schemas.openxmlformats.org/drawingml/2006/main'}
            R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed'
            for anc in root:
                frm=anc.find('xdr:from',ns)
                if frm is None: continue
                rowel=frm.find('xdr:row',ns)
                blip=anc.find('.//a:blip',ns)
                if rowel is None or blip is None: continue
                tgt=rels.get(blip.get(R))
                if not tgt: continue
                mp=tgt.lstrip('/') if tgt.startswith('/') else posixpath.normpath(posixpath.join('xl/drawings', tgt))
                if mp in names: out[int(rowel.text)+1]=z.read(mp)
    except Exception: pass
    return out

def import_foreign_xlsx(path):
    from openpyxl import load_workbook
    importid='import_'+re.sub(r'[^A-Za-z0-9]+','_',os.path.splitext(os.path.basename(path))[0])[:40]
    dd=day_dir(importid)
    wb=load_workbook(path); ws=wb.active; rows=list(ws.iter_rows(values_only=True))
    if not rows: save_caps(importid,[]); return importid
    head=[str(x).strip().lower() if x is not None else '' for x in rows[0]]
    def ci(*nm):
        for n in nm:
            if n in head: return head.index(n)
        return -1
    idx={'time':ci('timestamp','time'),'clip':ci('clip name','clip'),'flow':ci('flow'),'scenario':ci('scenario'),
         'testcase':ci('testcase','test case','test id','tcid'),'system':ci('system_name','system'),
         'desc':ci('description','desc'),'comment':ci('comment'),'transcript':ci('transcript')}
    imgs=extract_images_by_row(path); recs=[]
    for ri,r in enumerate(rows[1:], start=2):
        def g(k):
            i=idx[k]; return '' if (i<0 or i>=len(r) or r[i] is None) else str(r[i])
        shot=''
        if ri in imgs:
            shot='%s__row%04d.png'%(importid,ri)
            open(os.path.join(dd,'screenshots',shot),'wb').write(imgs[ri])
        recs.append({'id':'%s_%d'%(importid,ri),'type':'image','clip':g('clip'),'name':importid,'date':importid,
                     'time':0,'time_hms':g('time'),'flow':g('flow'),'scenario':g('scenario'),'testcase':g('testcase'),
                     'system':g('system'),'description':g('desc'),'comment':g('comment'),'transcript':g('transcript'),'shot':shot})
    save_caps(importid,recs); return importid


HTML = r'''<!doctype html><html lang="th"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>__APP__</title>
<style>
:root{--bg:#0a0f1c;--panel:#121c33;--panel2:#0f1830;--border:#23314f;--border2:#2d3f63;
--txt:#e6edf7;--muted:#8b9bb5;--muted2:#6b7a96;--accent:#3b82f6;--accent-d:#2563eb;
--green:#22c55e;--green-d:#16a34a;--red:#ef4444;--h:38px;--shadow:0 6px 20px rgba(0,0,0,.35)}
*{box-sizing:border-box} html,body{height:100%}
body{margin:0;font-family:-apple-system,'Segoe UI','Leelawadee UI',Tahoma,sans-serif;
background:radial-gradient(1200px 600px at 80% -10%,#16224080,transparent),var(--bg);color:var(--txt);font-size:13px}
::-webkit-scrollbar{width:10px;height:10px}::-webkit-scrollbar-thumb{background:#2a3a5a;border-radius:6px;border:2px solid transparent;background-clip:padding-box}
::-webkit-scrollbar-thumb:hover{background:#374b73}::-webkit-scrollbar-track{background:transparent}
header{display:flex;align-items:center;gap:14px;padding:12px 18px;background:linear-gradient(90deg,#13203d,#0f1830);border-bottom:1px solid var(--border)}
.logo{width:36px;height:36px;border-radius:10px;display:grid;place-items:center;background:linear-gradient(135deg,var(--accent),#1e40af);font-size:18px;box-shadow:var(--shadow)}
header h1{font-size:16px;margin:0;font-weight:700} header .sub{font-size:11px;color:var(--muted)}
#wrap{display:grid;grid-template-columns:230px 1fr 330px;gap:12px;padding:12px;height:calc(100vh - 61px)}
.card{background:linear-gradient(180deg,var(--panel),var(--panel2));border:1px solid var(--border);border-radius:14px;padding:12px;overflow:auto;box-shadow:var(--shadow)}
.card-h{font-size:11px;font-weight:700;color:#aebfdc;text-transform:uppercase;letter-spacing:.6px;margin:0 0 8px;display:flex;align-items:center;gap:6px}
.day{font-size:11px;font-weight:700;color:#7fd0ff;margin:12px 0 4px;display:flex;align-items:center;gap:6px}
.day::before{content:"";width:6px;height:6px;border-radius:50%;background:#7fd0ff}
.clip{display:flex;align-items:center;gap:8px;padding:7px 9px;border-radius:9px;cursor:pointer;color:#cdd9ee;border:1px solid transparent;transition:.12s;font-size:12px}
.clip:hover{background:#1a2742;border-color:var(--border)} .clip.active{background:linear-gradient(90deg,var(--accent-d),#1e3a8a);color:#fff}
.clip .nt{font-size:9px;color:#ffd27f;margin-left:auto}
#clipTitle{font-size:13px;font-weight:700;color:#cfe0ff;margin-bottom:8px}
.videoBox{border-radius:12px;overflow:hidden;border:1px solid var(--border);background:#000;box-shadow:var(--shadow);position:relative}
video{width:100%;display:block;max-height:44vh;background:#000}
.recdot{position:absolute;top:10px;left:10px;display:none;align-items:center;gap:6px;background:#0008;padding:5px 10px;border-radius:999px;font-size:11px;font-weight:700}
.recdot.on{display:flex} .recdot i{width:9px;height:9px;border-radius:50%;background:var(--red);animation:bl 1s infinite}
@keyframes bl{50%{opacity:.3}}
.bar{display:flex;align-items:center;gap:8px;margin:10px 0;flex-wrap:wrap} .spacer{flex:1}
.time{font-family:Consolas,monospace;font-size:12px;color:#9fe;background:#0c1426;border:1px solid var(--border);border-radius:9px;padding:8px 11px}
.btn{height:var(--h);min-width:var(--h);padding:0 14px;border:0;border-radius:10px;cursor:pointer;font-size:13px;font-weight:600;font-family:inherit;color:#fff;display:inline-flex;align-items:center;justify-content:center;gap:7px;transition:transform .1s,filter .1s;white-space:nowrap}
.btn:hover{transform:translateY(-1px);filter:brightness(1.06)} .btn:active{transform:translateY(0)}
.btn-primary{background:linear-gradient(135deg,var(--accent),var(--accent-d));box-shadow:0 3px 12px #2563eb44}
.btn-danger{background:#3a1d24;border:1px solid #5a2a33;color:#ff9b9b;height:30px;min-width:30px;padding:0 9px;border-radius:8px;font-size:12px}
.btn-danger:hover{background:#52262f}
.capture{height:46px;padding:0 20px;font-size:15px;font-weight:700;background:linear-gradient(135deg,var(--green),var(--green-d));box-shadow:0 4px 16px #16a34a55}
.record{height:46px;padding:0 18px;font-size:14px;font-weight:700;background:linear-gradient(135deg,#475569,#334155);border:1px solid #5a6b86}
.record.recording{background:linear-gradient(135deg,var(--red),#b91c1c);box-shadow:0 4px 16px #ef444455}
.kbd{background:#0b3a22;border:1px solid #1f7a47;border-radius:6px;padding:1px 7px;font-size:11px;font-weight:700;font-family:monospace}
.record .kbd{background:#3a1414;border-color:#7a1f1f}
.segctl{display:inline-flex;background:#0c1426;border:1px solid var(--border2);border-radius:10px;overflow:hidden}
.segctl .btn{height:36px;border-radius:0;background:transparent;border-right:1px solid var(--border2);min-width:52px;color:#bcd}
.segctl .btn:last-child{border-right:0} .segctl .btn:hover{background:#1a2742;transform:none;filter:none}
.form{display:flex;flex-direction:column;gap:9px;background:#0d1730;border:1px solid var(--border);border-radius:12px;padding:12px}
.frow{display:flex;align-items:center;gap:9px;flex-wrap:wrap}
.frow>label.lbl{width:64px;font-size:11px;color:var(--muted);font-weight:600;text-align:right}
.chk{display:inline-flex;align-items:center;gap:6px;font-size:12px;color:#cdd9ee;background:#0a1325;border:1px solid var(--border2);padding:6px 10px;border-radius:9px;cursor:pointer;user-select:none}
.chk input{accent-color:var(--accent);width:15px;height:15px}
.field{height:36px;background:#0a1325;color:var(--txt);border:1px solid var(--border2);border-radius:9px;padding:0 10px;font-size:12.5px;font-family:inherit;transition:.12s}
.field:focus{outline:0;border-color:var(--accent);box-shadow:0 0 0 3px #3b82f633}
.field:disabled{opacity:.4} select.field{cursor:pointer} .grow{flex:1;min-width:120px}
.capHead{display:flex;align-items:center;gap:10px;margin:12px 0 7px} .capHead .ttl{font-weight:700;color:#cfe0ff}
.count{background:#16213b;border:1px solid var(--border2);border-radius:999px;padding:3px 11px;font-size:11px;color:#bcd}
.tableWrap{max-height:26vh;overflow:auto;border:1px solid var(--border);border-radius:12px}
table{width:100%;border-collapse:separate;border-spacing:0;font-size:11.5px}
th{background:#13203d;color:#aebfdc;font-weight:700;text-align:left;padding:8px;position:sticky;top:0;border-bottom:1px solid var(--border)}
td{padding:7px 8px;border-bottom:1px solid #1a2540;vertical-align:top} tr:hover td{background:#13203d80}
td img{width:120px;border-radius:7px;display:block;border:1px solid var(--border)}
.pill{display:inline-block;background:#16213b;border:1px solid var(--border2);border-radius:6px;padding:1px 8px;font-size:10.5px}
.sys{font-weight:700}.sys.Salesforce{color:#7ab8ff}.sys.Gmail{color:#ff9b9b}.sys.Mendix{color:#ffcf80}.sys.Google{color:#9be3a0}
#tline .tseg{padding:7px 9px;border-radius:9px;cursor:pointer;margin-bottom:3px;border:1px solid transparent;color:#c3d0e6;transition:.1s;font-size:12px}
#tline .tseg:hover{background:#16213b} #tline .tseg.cur{background:#13203d;box-shadow:inset 3px 0 0 var(--accent)}
#tline .ts{font-family:monospace;font-size:10px;color:#7fe;margin-right:7px} #tline .sp{font-size:9px;color:var(--muted2);margin-right:5px}
.empty{color:var(--muted2);padding:12px;font-size:12px;text-align:center}
#toast{position:fixed;bottom:24px;left:50%;transform:translateX(-50%) translateY(30px);opacity:0;background:linear-gradient(135deg,var(--green),var(--green-d));color:#fff;font-weight:700;padding:11px 22px;border-radius:12px;box-shadow:0 8px 30px #000a;transition:.25s;z-index:80;pointer-events:none}
#toast.show{opacity:1;transform:translateX(-50%) translateY(0)}
#ov{position:fixed;inset:0;background:#070b14ee;z-index:60;display:none;padding:18px}#ov.show{display:flex}
.ovcard{background:var(--panel);border:1px solid var(--border);border-radius:16px;flex:1;display:flex;flex-direction:column;overflow:hidden;box-shadow:var(--shadow)}
.ovhead{display:flex;align-items:center;gap:12px;padding:13px 16px;border-bottom:1px solid var(--border)} .ovhead h2{font-size:15px;margin:0;font-weight:700;color:#cfe0ff}
.ovbody{flex:1;overflow:auto;padding:8px} #ovTbl{width:100%;border-collapse:separate;border-spacing:0;font-size:11.5px}
#ovTbl th{position:sticky;top:0;background:#13203d;color:#aebfdc;padding:8px;text-align:left;border-bottom:1px solid var(--border);z-index:1}
#ovTbl td{padding:6px 7px;border-bottom:1px solid #1a2540;vertical-align:top} #ovTbl td img{width:140px;border-radius:7px;border:1px solid var(--border);display:block}
#ovTbl .field{height:30px;min-width:90px} .saveDot{font-size:11px;color:#9be3a0;opacity:0;transition:.2s}.saveDot.show{opacity:1}

#landing{position:fixed;inset:0;background:#070b14f7;z-index:90;display:none;align-items:center;justify-content:center;padding:24px}
.lcard{max-width:780px;width:100%} .lcard h2{font-size:20px;color:#cfe0ff;text-align:center;margin:0 0 6px}
.lcard .ls{font-size:12px;color:var(--muted);text-align:center;margin:0 0 18px}
.lrow{display:grid;grid-template-columns:1fr 1fr;gap:16px}
.lopt{background:linear-gradient(180deg,var(--panel),var(--panel2));border:1px solid var(--border);border-radius:16px;padding:20px;box-shadow:var(--shadow);display:flex;flex-direction:column}
.lopt .lico{font-size:32px}.lopt h3{margin:8px 0 6px;font-size:16px}.lopt p{font-size:12.5px;color:var(--muted);line-height:1.6;flex:1}
.lopt code{background:#0a1325;border:1px solid var(--border2);border-radius:5px;padding:1px 6px;color:#9fe}
.hintbox{margin-top:16px;background:#3a2a14;border:1px solid #6a4a1f;color:#ffd9a0;padding:10px 14px;border-radius:10px;font-size:12.5px;text-align:center}
</style></head><body>
<header><div class="logo">🎬</div>
<div><h1>__APP__</h1><div class="sub">Universal clip review · capture · record · export</div></div>
<input type="file" id="tcFile" accept=".csv,.xlsx,.xls" style="display:none">
<button id="homeBtn" class="btn" style="margin-left:auto;background:#2d63b5">🏠 กลับหน้าแรก</button><button id="tcBtn" class="btn" style="margin-left:8px;background:#16213b;border:1px solid var(--border2)">📥 Import test cases</button><button id="reviewBtn" class="btn btn-primary" style="margin-left:8px">📋 ดู/แก้ Excel</button></header>
<div id="wrap">
  <aside class="card"><div class="card-h">📁 Clips (by date)</div><div id="clipList"></div></aside>
  <main class="card">
    <div id="clipTitle">— ยังไม่ได้เลือกคลิป —</div>
    <div class="videoBox"><video id="vid" controls preload="metadata"></video><div class="recdot" id="recDot"><i></i>REC <span id="recT">0s</span></div></div>
    <div class="bar">
      <button id="capBtn" class="btn capture">📸 Capture <span class="kbd">C</span></button>
      <button id="recBtn" class="btn record">⏺ อัดวิดีโอ <span class="kbd">R</span></button>
      <div class="segctl"><button class="btn" onclick="skip(-5)">⏪5s</button><button class="btn" onclick="skip(-1)">−1s</button><button class="btn" onclick="skip(1)">+1s</button><button class="btn" onclick="skip(5)">5s⏩</button></div>
      <div class="spacer"></div><div class="time" id="tc">00:00:00 / 00:00:00</div>
    </div>
    <div class="form">
      <div class="frow">
        <label class="chk"><input type="checkbox" id="useFlow" checked> Flow</label>
        <select id="f_flow" class="field" style="width:96px"></select>
        <label class="chk"><input type="checkbox" id="useScn"> Scenario</label>
        <input id="f_scn" class="field" placeholder="scenario" style="width:150px" disabled>
      </div>
      <div class="frow"><label class="lbl">Testcase</label><input id="f_tc" class="field grow" list="tcList" placeholder="เช่น TC-001 (พิมพ์/เลือกจากที่นำเข้า)">
        <label class="lbl">System</label><select id="f_sys" class="field"><option>Salesforce</option><option>Mendix</option><option>Gmail</option><option>Google Sheet</option><option>Other</option></select>
        <input id="f_sys_other" class="field" placeholder="ระบุระบบ…" style="display:none;width:150px"></div>
      <div class="frow"><label class="lbl">Desc</label><input id="f_desc" class="field grow" placeholder="คำอธิบายสั้น ๆ"></div>
      <div class="frow"><label class="lbl">Comment</label><input id="f_cm" class="field grow" placeholder="หมายเหตุ / remark"></div>
    </div>
    <datalist id="tcList"></datalist>
    <div class="capHead"><span class="ttl">🖼 ภาพ/คลิปที่เก็บวันนี้</span><span class="count" id="capCount">0</span>
      <div class="spacer"></div><button id="expBtn" class="btn btn-primary">⬇ Export Excel วันนี้</button></div>
    <div class="tableWrap"><table id="capTbl"><thead><tr><th>เวลา</th><th>Flow</th><th>Scn</th><th>Testcase</th><th>System</th><th>Desc</th><th>ภาพ</th><th></th></tr></thead><tbody></tbody></table></div>
  </main>
  <aside class="card"><div class="card-h">💬 Transcript <span style="text-transform:none;color:var(--muted2);font-weight:400">· คลิกเพื่อกระโดด</span></div><div id="tline"></div></aside>
</div>
<canvas id="cv" style="display:none"></canvas>
<div id="ov"><div class="ovcard"><div class="ovhead"><h2>📋 ดู/แก้ข้อมูล Excel (ต่อวัน)</h2>
  <label style="color:var(--muted);font-size:12px">วันที่</label><select id="ovDate" class="field" style="width:auto"></select>
  <span class="count" id="ovCount">0</span><span class="saveDot" id="ovSave">บันทึกแล้ว ✓</span><div class="spacer"></div>
  <button class="btn btn-primary" id="ovExport">⬇ Export Excel</button>
  <button class="btn" style="background:#16213b;border:1px solid var(--border2)" id="ovClose">✕ ปิด</button></div>
 <div class="ovbody"><table id="ovTbl"><thead><tr><th>ภาพ</th><th>เวลา</th><th>คลิป</th><th>Flow</th><th>Scenario</th><th>Testcase</th><th>System</th><th>Description</th><th>Comment</th><th>Transcript</th><th></th></tr></thead><tbody></tbody></table></div>
</div></div>
<div id="landing"><div class="lcard">
 <h2>เริ่มต้นใช้งาน</h2><div class="ls">เลือกว่าจะเริ่มงานใหม่ หรือแก้งานเก่า</div>
 <div class="lrow">
  <div class="lopt"><div class="lico">🆕</div><h3>เริ่มงานใหม่</h3>
   <p>วางไฟล์วิดีโอ <code>.mp4</code> ไว้ในโฟลเดอร์ <code>ORIGINAL-RECORD</code> ระบบจะดึงมาให้อัตโนมัติ แล้วเริ่มดู/แคป/อัด ได้เลย</p>
   <button class="btn capture" id="optNew" style="height:42px;margin-top:10px">เริ่มงานใหม่ →</button></div>
  <div class="lopt"><div class="lico">✏️</div><h3>แก้งานเก่า</h3>
   <p>วางไฟล์ <code>.xlsx</code> ที่จะแก้ไว้ในโฟลเดอร์ <code>EDIT-EXCEL</code> (หรือเลือกงานที่ถอดไว้แล้ว) ระบบจะดึงมาให้เลือก</p>
   <select id="oldPick" class="field" style="width:100%;margin:6px 0 10px"></select>
   <button class="btn btn-primary" id="optOld" style="height:42px;width:100%">โหลดมาแก้ →</button></div>
 </div>
 <div id="newHint" class="hintbox" style="display:none">⚠️ ยังไม่พบวิดีโอใน ORIGINAL-RECORD — วางไฟล์ .mp4 แล้วกดปุ่มนี้ใหม่</div>
</div></div>
<div id="toast">บันทึกแล้ว ✓</div>
<script>
let DAYS={},curClip=null,curDate=null,segs=[],curSegIdx=-1,curStore='manual';
const vid=document.getElementById('vid'),cv=document.getElementById('cv'),fsel=document.getElementById('f_flow');
for(let i=1;i<=35;i++){let o=document.createElement('option');o.value=i;o.textContent=i;fsel.appendChild(o);}
function esc(s){return (s==null?'':String(s)).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');}
function fmt(t){t=Math.round(t||0);return String(Math.floor(t/3600)).padStart(2,'0')+':'+String(Math.floor(t%3600/60)).padStart(2,'0')+':'+String(t%60).padStart(2,'0');}
document.getElementById('useFlow').onchange=e=>{fsel.disabled=!e.target.checked;};
document.getElementById('useScn').onchange=e=>{document.getElementById('f_scn').disabled=!e.target.checked;};
document.getElementById('f_sys').onchange=e=>{document.getElementById('f_sys_other').style.display=(e.target.value==='Other')?'':'none';};
async function loadDays(){
  DAYS=await (await fetch('/api/days')).json();const el=document.getElementById('clipList');el.innerHTML='';
  const keys=Object.keys(DAYS);if(!keys.length){el.innerHTML='<div class="empty">ไม่พบคลิปใน ORIGINAL-RECORD</div>';return;}
  for(const d of keys){const dd=document.createElement('div');dd.className='day';dd.textContent=d.slice(0,4)+'-'+d.slice(4,6)+'-'+d.slice(6,8);el.appendChild(dd);
    for(const c of DAYS[d]){const x=document.createElement('div');x.className='clip';
      x.innerHTML='<span>🎞</span><span>'+esc(c.label)+'</span>'+(c.has_transcript?'':'<span class="nt">no transcript</span>');
      x.onclick=()=>selectClip(c,d,x);el.appendChild(x);}}
}
async function selectClip(c,d,el){document.querySelectorAll('.clip').forEach(e=>e.classList.remove('active'));el.classList.add('active');
  curClip=c.name;curDate=d;document.getElementById('clipTitle').textContent='🎞 '+c.file;
  vid.src='/media?clip='+encodeURIComponent(c.file);
  segs=await (await fetch('/api/transcript?clip='+encodeURIComponent(c.name))).json();renderTranscript();loadState();}
function renderTranscript(){const t=document.getElementById('tline');t.innerHTML='';
  if(!segs.length){t.innerHTML='<div class="empty">— ไม่มี transcript —</div>';return;}
  segs.forEach((s,i)=>{const d=document.createElement('div');d.className='tseg';d.dataset.i=i;
    d.innerHTML='<span class="ts">'+fmt(s.start)+'</span>'+(s.speaker?'<span class="sp">'+esc(s.speaker)+'</span>':'')+esc(s.text);
    d.onclick=()=>{vid.currentTime=s.start;vid.play();};t.appendChild(d);});}
function curSeg(){let tt=vid.currentTime;for(let i=0;i<segs.length;i++){if(tt>=segs[i].start-0.3&&tt<=segs[i].end+0.3)return i;}return -1;}
vid.addEventListener('timeupdate',()=>{document.getElementById('tc').textContent=fmt(vid.currentTime)+' / '+fmt(vid.duration||0);
  const i=curSeg();if(i!==curSegIdx){curSegIdx=i;document.querySelectorAll('#tline .tseg').forEach(e=>e.classList.remove('cur'));
    if(i>=0){const e=document.querySelector('#tline .tseg[data-i="'+i+'"]');if(e){e.classList.add('cur');e.scrollIntoView({block:'center',behavior:'smooth'});}}}});
function skip(s){vid.currentTime=Math.max(0,Math.min((vid.duration||1e9),vid.currentTime+s));}
function effSystem(){const s=document.getElementById('f_sys').value;return s==='Other'?(document.getElementById('f_sys_other').value||'Other'):s;}
function meta(){return {flow:document.getElementById('useFlow').checked?fsel.value:'',
  scenario:document.getElementById('useScn').checked?document.getElementById('f_scn').value:'',
  testcase:document.getElementById('f_tc').value,system:effSystem(),
  description:document.getElementById('f_desc').value,comment:document.getElementById('f_cm').value};}
async function capture(){if(!curClip){toast('เลือกคลิปก่อน',1);return;}if(!vid.videoWidth){toast('วิดีโอยังไม่พร้อม',1);return;}
  cv.width=vid.videoWidth;cv.height=vid.videoHeight;cv.getContext('2d').drawImage(vid,0,0,cv.width,cv.height);
  const i=curSeg();const m=meta();
  const rec=Object.assign({clip:document.getElementById('clipTitle').textContent.replace('🎞 ',''),name:curClip,date:curDate,store:curStore,time:vid.currentTime,transcript:(i>=0?segs[i].text:''),image:cv.toDataURL('image/png')},m);
  const r=await (await fetch('/api/capture',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify(rec)})).json();
  if(r.ok){addRow(r.record);toast('บันทึกภาพแล้ว ✓');}}
let mediaRec=null,recChunks=[],recStart=0,recT0=0,recTimer=null;
async function toggleRec(){
  if(mediaRec&&mediaRec.state==='recording'){mediaRec.stop();return;}
  if(!curClip){toast('เลือกคลิปก่อน',1);return;}
  let stream;try{stream=vid.captureStream?vid.captureStream():vid.mozCaptureStream();}catch(e){toast('เบราว์เซอร์นี้อัดไม่ได้ (ใช้ Chrome/Edge)',1);return;}
  if(!stream){toast('อัดวิดีโอไม่รองรับ',1);return;}
  recChunks=[];recStart=vid.currentTime;
  try{mediaRec=new MediaRecorder(stream,{mimeType:'video/webm'});}catch(e){try{mediaRec=new MediaRecorder(stream);}catch(e2){toast('อัดวิดีโอไม่รองรับ',1);return;}}
  mediaRec.ondataavailable=e=>{if(e.data&&e.data.size)recChunks.push(e.data);};mediaRec.onstop=saveRec;
  mediaRec.start();if(vid.paused)vid.play();
  document.getElementById('recBtn').classList.add('recording');document.getElementById('recDot').classList.add('on');
  recT0=Date.now();recTimer=setInterval(()=>{document.getElementById('recT').textContent=Math.round((Date.now()-recT0)/1000)+'s';},500);}
async function saveRec(){clearInterval(recTimer);document.getElementById('recBtn').classList.remove('recording');document.getElementById('recDot').classList.remove('on');
  const blob=new Blob(recChunks,{type:'video/webm'});const dur=Math.max(1,Math.round(vid.currentTime-recStart));
  toast('กำลังบันทึกคลิป…');const reader=new FileReader();
  reader.onloadend=async()=>{const m=meta();
    const r=await (await fetch('/api/record_save',{method:'POST',headers:{'Content-Type':'application/json'},
      body:JSON.stringify(Object.assign({clip:document.getElementById('clipTitle').textContent.replace('🎞 ',''),name:curClip,date:curDate,store:curStore,start:recStart,dur:dur,data:reader.result},m))})).json();
    toast(r.ok?('อัดคลิปแล้ว ('+dur+'s) ✓ → '+r.file):'อัดไม่สำเร็จ',r.ok?0:1);};
  reader.readAsDataURL(blob);}
let toastT;function toast(msg,warn){const el=document.getElementById('toast');el.textContent=msg;
  el.style.background=warn?'linear-gradient(135deg,#f59e0b,#d97706)':'linear-gradient(135deg,var(--green),var(--green-d))';
  el.classList.add('show');clearTimeout(toastT);toastT=setTimeout(()=>el.classList.remove('show'),1600);}
function addRow(r){const tb=document.querySelector('#capTbl tbody');const tr=document.createElement('tr');
  tr.innerHTML='<td>'+esc(r.time_hms)+'</td><td><span class="pill">'+esc(r.flow)+'</span></td><td>'+esc(r.scenario)+'</td><td>'+esc(r.testcase)+'</td>'+
   '<td class="sys '+esc((r.system||'').split(" ")[0])+'">'+esc(r.system)+'</td><td>'+esc(r.description)+'</td>'+
   '<td><img loading="lazy" src="/shot?date='+r.date+'&name='+encodeURIComponent(r.shot)+'"></td><td><button class="btn-danger">✕</button></td>';
  tr.querySelector('.btn-danger').onclick=function(){del(r.id,this);};tb.prepend(tr);document.getElementById('capCount').textContent=tb.children.length;}
async function loadState(){const caps=await (await fetch('/api/state?date='+curDate+'&store='+curStore)).json();const tb=document.querySelector('#capTbl tbody');tb.innerHTML='';
  caps.filter(c=>c.name===curClip).reverse().forEach(addRow);document.getElementById('capCount').textContent=tb.children.length;}
async function del(id,btn){if(!confirm('ลบรายการนี้?'))return;
  await fetch('/api/delete',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({date:curDate,id:id})});
  btn.closest('tr').remove();document.getElementById('capCount').textContent=document.querySelectorAll('#capTbl tbody tr').length;}
document.getElementById('capBtn').onclick=capture;document.getElementById('recBtn').onclick=toggleRec;
document.getElementById('expBtn').onclick=async()=>{if(!curDate){toast('เลือกวันก่อน',1);return;}const r=await (await fetch('/api/export?date='+curDate+'&store='+curStore,{method:'POST'})).json();alert(r.ok?('Export แล้ว ('+r.kind+'):\n'+r.path):'ผิดพลาด: '+r.error);};
document.addEventListener('keydown',e=>{const t=document.activeElement.tagName;if(t==='INPUT'||t==='TEXTAREA'||t==='SELECT')return;if(e.key==='c')capture();if(e.key==='r')toggleRec();});
// testcase import
const tcFile=document.getElementById('tcFile');
document.getElementById('tcBtn').onclick=()=>tcFile.click();
tcFile.onchange=e=>{const f=e.target.files[0];if(!f)return;
  if(/\.csv$/i.test(f.name)){const r=new FileReader();r.onload=()=>{saveTcs(parseCsvIds(r.result));};r.readAsText(f);}
  else{const r=new FileReader();r.onloadend=async()=>{const res=await (await fetch('/api/import_xlsx',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({data:r.result})})).json();
    if(res.ok){applyTcList(res.ids);saveTcs(res.ids,true);}else toast('นำเข้าไม่สำเร็จ: '+(res.error||''),1);};r.readAsDataURL(f);}
  tcFile.value='';};
function parseCsvIds(text){const lines=text.split(/\r?\n/).filter(x=>x.trim());if(!lines.length)return [];
  const hl=lines[0].split(',').map(h=>h.toLowerCase().trim());let col=0;
  ['test id','testcase','test case','tcid','id','test_id'].some(k=>{const i=hl.indexOf(k);if(i>=0){col=i;return true;}return false;});
  const ids=[];for(let i=1;i<lines.length;i++){const c=lines[i].split(',');if(c[col]&&c[col].trim())ids.push(c[col].trim());}return ids;}
async function saveTcs(ids,skipPost){applyTcList(ids);if(!skipPost)await fetch('/api/save_testcases',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({ids:ids})});toast('นำเข้า '+ids.length+' test cases ✓');}
function applyTcList(ids){const dl=document.getElementById('tcList');dl.innerHTML='';ids.forEach(x=>{const o=document.createElement('option');o.value=x;dl.appendChild(o);});}
fetch('/api/testcases').then(r=>r.json()).then(d=>applyTcList(d.ids||[])).catch(()=>{});
// ===== review overlay (store-aware) + landing + mode =====
function flowSel(v){let o='<select class="field" data-f="flow"><option value=""'+(v?'':' selected')+'>—</option>';for(let i=1;i<=35;i++)o+='<option'+(String(i)===String(v)?' selected':'')+'>'+i+'</option>';return o+'</select>';}
function ovSel(){const v=document.getElementById('ovDate').value;const i=v.indexOf('|');return {date:i<0?v:v.slice(0,i),store:i<0?'manual':v.slice(i+1)};}
async function openReview(){let data={projects:[],files:[]};try{data=await (await fetch('/api/old_excels')).json();}catch(e){}
  const sel=document.getElementById('ovDate');sel.innerHTML='';
  (data.projects||[]).forEach(p=>{let o=document.createElement('option');o.value=p.date+'|'+p.store;o.textContent=(p.store==='auto'?'🤖 ':'📝 ')+p.date.slice(0,4)+'-'+p.date.slice(4,6)+'-'+p.date.slice(6,8)+' · '+p.count+' ('+p.store+')';sel.appendChild(o);});
  if(!sel.options.length){let o=document.createElement('option');o.value='';o.textContent='— ไม่มีงานเก่า —';sel.appendChild(o);}
  if(curDate){const want=curDate+'|'+curStore;if([...sel.options].some(o=>o.value===want))sel.value=want;}
  document.getElementById('ov').classList.add('show');loadReview();}
async function loadReview(){const {date:d,store}=ovSel();if(!d)return;
  let caps=[];try{caps=await (await fetch('/api/state?date='+d+'&store='+store)).json();}catch(e){}
  caps.sort((a,b)=>(parseInt(a.flow||0)-parseInt(b.flow||0))||String(a.scenario||'').localeCompare(String(b.scenario||''))||String(a.testcase||'').localeCompare(String(b.testcase||''))||((a.time||0)-(b.time||0)));
  document.getElementById('ovCount').textContent=caps.length+' รายการ';const tb=document.querySelector('#ovTbl tbody');tb.innerHTML='';
  if(!caps.length){tb.innerHTML='<tr><td colspan="11" class="empty">ยังไม่มีข้อมูล</td></tr>';return;}
  caps.forEach(r=>{const tr=document.createElement('tr');
    tr.innerHTML='<td><img loading="lazy" src="/shot?date='+d+'&name='+encodeURIComponent(r.shot||'')+'"></td>'+
     '<td>'+esc(r.time_hms)+'</td><td>'+esc(r.clip)+'</td><td>'+flowSel(r.flow)+'</td>'+
     '<td><input class="field" data-f="scenario" value="'+esc(r.scenario)+'" style="min-width:90px"></td>'+
     '<td><input class="field" data-f="testcase" value="'+esc(r.testcase)+'" list="tcList"></td>'+
     '<td><input class="field" data-f="system" value="'+esc(r.system)+'" style="min-width:110px"></td>'+
     '<td><input class="field" data-f="description" value="'+esc(r.description)+'" style="min-width:180px"></td>'+
     '<td><input class="field" data-f="comment" value="'+esc(r.comment)+'" style="min-width:140px"></td>'+
     '<td style="max-width:220px;color:var(--muted)">'+esc(r.transcript)+'</td><td><button class="btn-danger">✕</button></td>';
    tr.querySelectorAll('[data-f]').forEach(inp=>inp.addEventListener('change',()=>patchRec(d,store,r.id,inp.dataset.f,inp.value)));
    tr.querySelector('.btn-danger').onclick=async()=>{if(!confirm('ลบ?'))return;await fetch('/api/delete',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({date:d,store:store,id:r.id})});tr.remove();document.getElementById('ovCount').textContent=document.querySelectorAll('#ovTbl tbody tr').length+' รายการ';};
    tb.appendChild(tr);});}
async function patchRec(date,store,id,field,value){await fetch('/api/update',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({date:date,store:store,id:id,patch:{[field]:value}})});const s=document.getElementById('ovSave');s.classList.add('show');setTimeout(()=>s.classList.remove('show'),900);}
document.getElementById('reviewBtn').onclick=openReview;
document.getElementById('ovClose').onclick=()=>document.getElementById('ov').classList.remove('show');
document.getElementById('ovDate').onchange=loadReview;
document.getElementById('ovExport').onclick=async()=>{const {date:d,store}=ovSel();const r=await (await fetch('/api/export?date='+d+'&store='+store,{method:'POST'})).json();alert(r.ok?('Export แล้ว ('+r.kind+'):\n'+r.path):'ผิดพลาด: '+r.error);};
function setMode(m){document.getElementById('reviewBtn').style.display=(m==='old')?'':'none';document.getElementById('tcBtn').style.display=(m==='old')?'':'none';}
function showLanding(){document.getElementById('landing').style.display='flex';populateOld();}
function hideLanding(){document.getElementById('landing').style.display='none';}
async function populateOld(){const sel=document.getElementById('oldPick');sel.innerHTML='';
  let data={projects:[],files:[]};try{data=await (await fetch('/api/old_excels')).json();}catch(e){}
  (data.projects||[]).forEach(p=>{let o=document.createElement('option');o.value='project:'+p.date+'|'+p.store;o.textContent=(p.store==='auto'?'🤖 ':'📝 ')+p.date.slice(0,4)+'-'+p.date.slice(4,6)+'-'+p.date.slice(6,8)+' · '+p.count+' รายการ ('+p.store+')';sel.appendChild(o);});
  (data.files||[]).forEach(f=>{let o=document.createElement('option');o.value='file:'+f;o.textContent='📄 '+f+'  (EDIT-EXCEL)';sel.appendChild(o);});
  if(!sel.options.length){let o=document.createElement('option');o.value='';o.textContent='— ไม่พบงานเก่า / ไฟล์ใน EDIT-EXCEL —';sel.appendChild(o);}}
document.getElementById('optNew').onclick=()=>{if(!Object.keys(DAYS).length){document.getElementById('newHint').style.display='block';return;}curStore='manual';curDate=null;document.querySelector('#capTbl tbody').innerHTML='';document.getElementById('capCount').textContent='0';setMode('new');hideLanding();};
document.getElementById('optOld').onclick=async()=>{const v=document.getElementById('oldPick').value;if(!v){toast('ไม่มีงานเก่าให้เลือก',1);return;}
  const kind=v.split(':')[0],val=v.slice(v.indexOf(':')+1);
  const r=await (await fetch('/api/load_old',{method:'POST',headers:{'Content-Type':'application/json'},body:JSON.stringify({kind:kind,value:val})})).json();
  if(r.ok){setMode('old');hideLanding();curDate=r.date;curStore=r.store||'manual';await openReview();const want=r.date+'|'+(r.store||'manual');const sel=document.getElementById('ovDate');if(![...sel.options].some(o=>o.value===want)){let o=document.createElement('option');o.value=want;o.textContent=r.date;sel.appendChild(o);}sel.value=want;loadReview();}
  else toast('โหลดไม่สำเร็จ: '+(r.error||''),1);};
document.getElementById('homeBtn').onclick=showLanding;
setMode('new');
loadDays().then(showLanding);
</script></body></html>'''
HTML = HTML.replace('__APP__', APP_NAME)

class H(BaseHTTPRequestHandler):
    def log_message(self,*a): pass
    def _json(self,obj,code=200):
        b=json.dumps(obj,ensure_ascii=False).encode('utf-8');self.send_response(code)
        self.send_header('Content-Type','application/json; charset=utf-8');self.send_header('Content-Length',str(len(b)));self.end_headers();self.wfile.write(b)
    def _html(self,s):
        b=s.encode('utf-8');self.send_response(200);self.send_header('Content-Type','text/html; charset=utf-8');self.send_header('Content-Length',str(len(b)));self.end_headers();self.wfile.write(b)
    def do_GET(self):
        try: return self._get()
        except Exception as e:
            try: self._json({'error':str(e)},500)
            except Exception: pass
    def _get(self):
        u=urlparse(self.path);q=parse_qs(u.query);p=u.path
        if p=='/': return self._html(HTML)
        if p=='/api/days': return self._json(list_days())
        if p=='/api/transcript': return self._json(load_transcript(q.get('clip',[''])[0]))
        if p=='/api/state': return self._json(load_caps(q.get('date',[''])[0], q.get('store',['manual'])[0]))
        if p=='/api/testcases': return self._json(load_tcs())
        if p=='/api/old_excels':
            res={'projects':[],'files':[]}
            try:
                for dd in sorted(os.listdir(OUT)):
                    for store,sfx in [('auto','captures_auto.json'),('manual','captures.json')]:
                        cf=os.path.join(OUT,dd,sfx)
                        if os.path.isfile(cf):
                            try: n=len(json.load(open(cf,encoding='utf-8')))
                            except Exception: n=0
                            if n>0: res['projects'].append({'date':dd,'store':store,'count':n})
            except Exception: pass
            try:
                for f in sorted(os.listdir(EDITX)):
                    if f.lower().endswith(('.xlsx','.xls')): res['files'].append(f)
            except Exception: pass
            return self._json(res)
        if p=='/api/review_dates':
            res=[]
            try:
                for dd in sorted(os.listdir(OUT)):
                    cf=os.path.join(OUT,dd,'captures.json')
                    if os.path.isfile(cf):
                        try: n=len(json.load(open(cf,encoding='utf-8')))
                        except Exception: n=0
                        if n>0: res.append({'date':dd,'count':n})
            except Exception: pass
            return self._json(res)
        if p=='/media':
            fn=q.get('clip',[''])[0]
            if not DATE_RE.match(fn): return self._json({'error':'bad'},400)
            return self.serve_range(os.path.join(REC,fn))
        if p=='/shot':
            d=q.get('date',[''])[0];name=os.path.basename(q.get('name',[''])[0])
            cand=os.path.join(OUT,d,'screenshots',name)
            if not os.path.isfile(cand) and '__' in name:
                c2=os.path.join(OUT,'screenshots',name.split('__')[0],name)
                if os.path.isfile(c2): cand=c2
            return self.serve_range(cand)
        self._json({'error':'not found'},404)
    def do_POST(self):
        try: return self._post()
        except Exception as e:
            try: self._json({'error':str(e)},500)
            except Exception: pass
    def _post(self):
        u=urlparse(self.path);q=parse_qs(u.query);p=u.path
        ln=int(self.headers.get('Content-Length',0));body=self.rfile.read(ln) if ln else b''
        data=json.loads(body) if body else {}
        if p=='/api/capture':
            d=data['date'];store=data.get('store','manual');caps=load_caps(d,store)
            idx=len([c for c in caps if c.get('name')==data['name']])+1
            shot='%s__%s__%03d.png'%(data['name'],hms(data['time']),idx)
            open(os.path.join(day_dir(d),'screenshots',shot),'wb').write(base64.b64decode(data['image'].split(',',1)[1]))
            rec={'id':'%s_%d'%(data['name'],int(data['time']*1000)),'type':'image','clip':data.get('clip'),'name':data['name'],'date':d,
                 'time':data['time'],'time_hms':hmsc(data['time']),'flow':data.get('flow'),'scenario':data.get('scenario'),
                 'testcase':data.get('testcase'),'system':data.get('system'),'description':data.get('description'),
                 'comment':data.get('comment'),'transcript':data.get('transcript'),'shot':shot}
            rec['store']=store;caps.append(rec);save_caps(d,caps,store);return self._json({'ok':True,'record':rec})
        if p=='/api/record_save':
            d=data['date'];rdir=os.path.join(day_dir(d),'recordings');os.makedirs(rdir,exist_ok=True)
            fn='%s__%s__%ds.webm'%(data['name'],hms(data['start']),int(data.get('dur',0)))
            open(os.path.join(rdir,fn),'wb').write(base64.b64decode(data['data'].split(',',1)[1]))
            meta_p=os.path.join(rdir,'recordings.json')
            recs=json.load(open(meta_p,encoding='utf-8')) if os.path.isfile(meta_p) else []
            recs.append({'clip':data.get('clip'),'name':data['name'],'date':d,'start':data['start'],'start_hms':hmsc(data['start']),
                         'dur':data.get('dur'),'flow':data.get('flow'),'scenario':data.get('scenario'),'testcase':data.get('testcase'),
                         'system':data.get('system'),'description':data.get('description'),'comment':data.get('comment'),'file':fn})
            json.dump(recs,open(meta_p,'w',encoding='utf-8'),ensure_ascii=False,indent=1)
            return self._json({'ok':True,'file':'OUTPUT/%s/recordings/%s'%(d,fn)})
        if p=='/api/update':
            d=data['date'];store=data.get('store','manual');caps=load_caps(d,store)
            for c in caps:
                if c.get('id')==data.get('id'): c.update(data.get('patch',{}));break
            save_caps(d,caps,store);return self._json({'ok':True})
        if p=='/api/delete':
            d=data['date'];store=data.get('store','manual');caps=[c for c in load_caps(d,store) if c.get('id')!=data['id']];save_caps(d,caps,store);return self._json({'ok':True})
        if p=='/api/save_testcases':
            save_tcs({'ids':data.get('ids',[])});return self._json({'ok':True,'n':len(data.get('ids',[]))})
        if p=='/api/import_xlsx':
            try: ids=parse_xlsx_ids(data['data']);save_tcs({'ids':ids});return self._json({'ok':True,'ids':ids})
            except Exception as e: return self._json({'ok':False,'error':str(e)})
        if p=='/api/load_old':
            kind=data.get('kind'); val=data.get('value','')
            try:
                if kind=='file':
                    did=import_foreign_xlsx(os.path.join(EDITX, os.path.basename(val)))
                    return self._json({'ok':True,'date':did,'store':'manual'})
                dt,st=(val.split('|',1)+['manual'])[:2]
                return self._json({'ok':True,'date':dt,'store':st})
            except Exception as e: return self._json({'ok':False,'error':str(e)})
        if p=='/api/export':
            d=q.get('date',[''])[0];store=q.get('store',['manual'])[0]
            try: pth,kind=export_excel(d,store);return self._json({'ok':True,'path':pth,'kind':kind})
            except Exception as e: return self._json({'ok':False,'error':str(e)})
        self._json({'error':'not found'},404)
    def serve_range(self,path):
        if not os.path.isfile(path): self.send_response(404);self.end_headers();return
        size=os.path.getsize(path);ctype=mimetypes.guess_type(path)[0] or 'application/octet-stream';rng=self.headers.get('Range')
        if rng:
            m=re.match(r'bytes=(\d+)-(\d*)',rng);start=int(m.group(1));end=int(m.group(2)) if m.group(2) else size-1;end=min(end,size-1);length=end-start+1
            self.send_response(206);self.send_header('Content-Type',ctype);self.send_header('Accept-Ranges','bytes')
            self.send_header('Content-Range','bytes %d-%d/%d'%(start,end,size));self.send_header('Content-Length',str(length));self.end_headers()
            with open(path,'rb') as f:
                f.seek(start);rem=length
                while rem>0:
                    ch=f.read(min(262144,rem))
                    if not ch: break
                    try: self.wfile.write(ch)
                    except Exception: break
                    rem-=len(ch)
        else:
            self.send_response(200);self.send_header('Content-Type',ctype);self.send_header('Accept-Ranges','bytes');self.send_header('Content-Length',str(size));self.end_headers()
            with open(path,'rb') as f:
                while True:
                    ch=f.read(262144)
                    if not ch: break
                    try: self.wfile.write(ch)
                    except Exception: break

if __name__=='__main__':
    print(APP_NAME); print('DATA :',DATA); print('VIDEO:',REC); print('TRANS:',TRX); print('OUT  :',OUT); print('EDIT :',EDITX)
    print('Serving on http://%s:%d  (open http://localhost:%d in your browser)'%(HOST,PORT,PORT))
    if HOST in ('127.0.0.1','localhost'):
        try: webbrowser.open('http://localhost:%d'%PORT)
        except Exception: pass
    ThreadingHTTPServer((HOST,PORT),H).serve_forever()
