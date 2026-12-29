from urllib.parse import urlencode
from flask import flash, get_flashed_messages, Flask, render_template_string, request, redirect, session, abort, send_file, Response
from datetime import date,timedelta
from pathlib import Path
import sqlite3, secrets, io, os
from collections import Counter
from openpyxl import Workbook
app=Flask(__name__); app.secret_key=os.environ.get('SECRET_KEY') or secrets.token_hex(32)
DB=Path(__file__).with_name('demo.sqlite3')
def db():
 c=sqlite3.connect(DB); c.row_factory=sqlite3.Row; c.execute('PRAGMA foreign_keys=ON'); return c
def day(n=0): return (date.today()+timedelta(days=n)).isoformat()
with db() as c:
 c.executescript('CREATE TABLE IF NOT EXISTS vehicles(id TEXT PRIMARY KEY, model TEXT, kind TEXT, km INTEGER); CREATE TABLE IF NOT EXISTS jobs(id INTEGER PRIMARY KEY, vehicle TEXT REFERENCES vehicles(id), day TEXT, service TEXT, state TEXT, note TEXT); CREATE TABLE IF NOT EXISTS appointments(id INTEGER PRIMARY KEY, vehicle TEXT REFERENCES vehicles(id), day TEXT, note TEXT);')
 if not c.execute('SELECT 1 FROM vehicles').fetchone():
  for i in range(48):
   p=f'DEMO-{i+1:03}'; kind,model=[('Tractor','Volvo FH 540'),('Rigid truck','Scania P 320'),('Semi-trailer','Randon 3 axle'),('Light truck','Mercedes-Benz Atego')][i%4]; c.execute('INSERT INTO vehicles VALUES(?,?,?,?)',(p,model,kind,85000+i*7321))
   if i<46:
    age=2+i%6 if i<28 else 9+i%3 if i<36 else 12+i%6 if i<42 else 20+i%9
    c.execute('INSERT INTO jobs(vehicle,day,service,state,note) VALUES(?,?,?,?,?)',(p,day(-age),'Checklist','Completed','Routine safety inspection'))
    for j in range(i%5): c.execute('INSERT INTO jobs(vehicle,day,service,state,note) VALUES(?,?,?,?,?)',(p,day(-30-j*12),'Corrective','Completed','Sample maintenance record'))
   if i in (3,12,39,43): c.execute('INSERT INTO jobs(vehicle,day,service,state,note) VALUES(?,?,?,?,?)',(p,day(-1),'Corrective','In workshop','Brake and suspension inspection'))
   if i in (29,33,37,40): c.execute('INSERT INTO appointments(vehicle,day,note) VALUES(?,?,?)',(p,day(i%5+1),'Scheduled inspection'))
with db() as c:
 columns={r['name'] for r in c.execute('PRAGMA table_info(jobs)')}
 for name in ('wo','expected','completed'):
  if name not in columns: c.execute('ALTER TABLE jobs ADD COLUMN '+name+' TEXT')
 c.execute("UPDATE jobs SET wo=printf('WO-%04d',id) WHERE wo IS NULL")
 c.execute("UPDATE jobs SET completed=day WHERE state='Completed' AND completed IS NULL")
 c.execute('CREATE UNIQUE INDEX IF NOT EXISTS jobs_wo ON jobs(wo)')
STATES=['In progress','Awaiting parts','Awaiting approval','Ready for release']
def fleet(c):
 rows=[]
 for v in c.execute("SELECT v.*, (SELECT MAX(COALESCE(completed,day)) FROM jobs WHERE vehicle=v.id AND service='Checklist' AND state='Completed') last FROM vehicles v"):
  r=dict(v); age=(date.today()-date.fromisoformat(r['last'])).days if r['last'] else None; r.update(age=age,status='No history' if age is None else 'Overdue' if age>18 else 'Due soon' if age>=12 else 'To plan' if age>=9 else 'Regular',due=day(18-age) if age is not None else '—'); rows.append(r)
 return rows
@app.before_request
def protect():
 if 'csrf' not in session: session['csrf']=secrets.token_hex(24)
 if request.method=='POST' and request.form.get('csrf')!=session['csrf']: abort(403)
@app.route('/',defaults={'view':'dashboard'},methods=['GET','POST'])
@app.route('/<view>',methods=['GET','POST'])
def main(view):
 if view not in ['dashboard','fleet','alerts','workshop','preventive','schedule','history','vehicle']: abort(404)
 with db() as c:
  if request.method=='POST':
   f=request.form; p=f.get('vehicle'); action=f.get('action'); d=f.get('day',day())
   try: date.fromisoformat(d)
   except ValueError: abort(400)
   if action in ['job','schedule'] and not c.execute('SELECT 1 FROM vehicles WHERE id=?',(p,)).fetchone(): abort(400)
   if action=='complete':
    c.execute("UPDATE jobs SET state='Completed',completed=? WHERE id=? AND state!='Completed'",(day(),f.get('job')))
   elif action=='edit':
    expected=f.get('expected') or None
    if f.get('state') not in STATES: abort(400)
    old=c.execute('SELECT * FROM jobs WHERE id=? AND state!=?',(f.get('job'),'Completed')).fetchone()
    if not old: abort(404)
    if expected:
     try: date.fromisoformat(expected)
     except ValueError: abort(400)
     if expected<old['day']: abort(400)
    c.execute('UPDATE jobs SET state=?,expected=?,note=? WHERE id=?',(f['state'],expected,f.get('note',''),old['id']))
   elif action=='vehicle' and view=='fleet':
    try: c.execute('INSERT INTO vehicles VALUES(?,?,?,?)',(f['vehicle'].strip().upper(),f['model'],f['kind'],max(0,int(f['km']))))
    except (ValueError,sqlite3.IntegrityError): abort(400)
   elif action=='schedule': c.execute('INSERT INTO appointments(vehicle,day,note) VALUES(?,?,?)',(p,d,f.get('note','')))
   elif action=='job' and d<=day() and f.get('service') in ['Checklist','Corrective','Preventive']:
    wo=f.get('wo','').strip().upper(); expected=f.get('expected') or None
    if not wo or len(wo)>60 or not f.get('note','').strip(): abort(400)
    if expected:
     try: date.fromisoformat(expected)
     except ValueError: abort(400)
     if expected<d: abort(400)
    try: c.execute('INSERT INTO jobs(vehicle,day,service,state,note,wo,expected,completed) VALUES(?,?,?,?,?,?,?,?)',(p,d,f['service'],'In progress' if view=='workshop' else 'Completed',f['note'],wo,expected,None if view=='workshop' else d))
    except sqlite3.IntegrityError:
     flash('Work order number already exists.'); return redirect(request.full_path)
   else: abort(400)
   flash('Record saved successfully.')
   return redirect('/'+view+('?'+urlencode({'vehicle':p or request.args.get('vehicle')}) if view=='vehicle' and (p or request.args.get('vehicle')) else ''))
  allrows=fleet(c); counts=Counter(r['status'] for r in allrows); q=request.args.get('q','').lower(); status=request.args.get('status',''); selected=request.args.get('vehicle',''); detail=next((r for r in allrows if r['id']==selected),None); kind=request.args.get('kind',''); rows=[r for r in allrows if q in (r['id']+' '+r['model']).lower() and (not kind or r['kind']==kind) and (not status or r['status']==status) and (view!='alerts' or r['status']!='Regular')]; rows.sort(key=lambda r: (['Overdue','Due soon','To plan','No history','Regular'].index(r['status']),r['id']))
  jobs=c.execute('SELECT * FROM jobs ORDER BY day DESC,id DESC').fetchall(); ranking=Counter(j['vehicle'] for j in jobs if j['day']>=day(-90) and j['state']=='Completed'); ranks=ranking.most_common(5); waiting=sorted([r for r in allrows if r['age'] is not None],key=lambda r:-r['age'])[:5]; appointments=c.execute('SELECT * FROM appointments ORDER BY day').fetchall()
 openjobs=[j for j in jobs if j['state']!='Completed']; durations={j['id']:(date.today()-date.fromisoformat(j['day'])).days for j in openjobs}
 if view=='vehicle' and not detail: abort(404)
 return render_template_string(T,**locals(),today=day(),csrf=session['csrf'],states=STATES,statuses=['Regular','To plan','Due soon','Overdue','No history'])
@app.get('/favicon.svg')
def favicon():
 return Response('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 64"><rect width="64" height="64" rx="12" fill="#13283d"/><path d="M18 14h32v9H28v9h18v9H28v12H18z" fill="#ffcc32"/></svg>',mimetype='image/svg+xml')
@app.get('/export.xlsx')
def export():
 w=Workbook(); s=w.active;s.title='Fleet';s.append(['Vehicle','Model','Type','Odometer','Last checklist','Status']);
 with db() as c:
  for r in fleet(c): s.append([r[k] for k in ['id','model','kind','km','last','status']]);
  for name in ['jobs','appointments']:
   t=w.create_sheet(name); cur=c.execute('SELECT * FROM '+name);t.append([x[0] for x in cur.description]);
   for r in cur: t.append(list(r)); [setattr(cell,'data_type','s') for cell in t[t.max_row] if isinstance(cell.value,str)]
 for row in s.iter_rows():
  for cell in row:
   if isinstance(cell.value,str): cell.data_type='s'
 b=io.BytesIO();w.save(b);b.seek(0);return send_file(b,download_name='fleet-demo.xlsx',as_attachment=True)
T='''<!doctype html><html lang="en"><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1"><title>FleetOps | Demo</title><link rel="icon" href="/favicon.svg" type="image/svg+xml"><style>
*{box-sizing:border-box}body{margin:0;background:#eef3f8;color:#14283e;font:14px system-ui}header{background:#13283d;color:white;padding:20px 4%;display:flex;justify-content:space-between;align-items:center}header b{font-size:25px;color:#ffcc32}header small{color:#a8bfd5}nav{background:#1c354d;padding:10px 4%;display:flex;gap:8px;flex-wrap:wrap}nav a{color:#dce8f5;padding:10px 13px;border-radius:7px}nav a.active,nav a:hover{background:#34536d;color:#ffd34e}a{text-decoration:none;color:#1769a4}main{max-width:1450px;margin:auto;padding:28px}h1{font-size:30px;margin:0}h2{font-size:17px;margin:0 0 18px}small,.muted{color:#64788d}.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(140px,1fr));gap:14px;margin:24px 0}.card,section{background:white;border:1px solid #dce5ef;border-radius:13px;padding:20px;box-shadow:0 3px 10px #152c4510}.card strong{display:block;font-size:32px;margin:8px 0}.card:hover{transform:translateY(-2px)}.Regular{--c:#16865b;--bg:#e5f7ef}.To-plan{--c:#2563ae;--bg:#e8f1ff}.Due-soon{--c:#a86c0a;--bg:#fff2d7}.Overdue{--c:#c43b42;--bg:#ffe8e8}.No-history{--c:#64748b;--bg:#edf1f5}.card{color:var(--c,#1769a4);border-top:3px solid var(--c,#1769a4)}.pill{background:var(--bg,#edf1f5);color:var(--c,#345);padding:6px 10px;border-radius:20px;font-weight:600;white-space:nowrap}.grid{display:grid;grid-template-columns:1fr 1fr;gap:16px}section{margin-bottom:18px;overflow:auto}.bar{height:9px;background:#e5ebf2;border-radius:10px;overflow:hidden;margin:7px 0 14px}.bar i{display:block;height:100%;background:#2376b4;border-radius:10px}.bar.gold i{background:#d5a33a}.line{display:flex;justify-content:space-between}table{width:100%;border-collapse:collapse;white-space:nowrap}th,td{text-align:left;padding:13px 10px;border-bottom:1px solid #e8edf3}th{font-size:11px;text-transform:uppercase;color:#64788d}tr:hover td{background:#f6f9fc}.vehicle{display:flex;align-items:center;gap:12px}.truck{width:58px;height:40px;background:#e8f1fa;border-radius:8px;padding:6px;color:#24618c}form{display:flex;gap:10px;flex-wrap:wrap;align-items:center;margin:10px 0}input,select,button{font:inherit;padding:10px;border:1px solid #cbd7e3;border-radius:7px}button{background:#1769a4;color:white;border:0;cursor:pointer}footer{padding:20px;text-align:center;color:#64788d}@media(max-width:760px){main{padding:14px}.grid{grid-template-columns:1fr}header{flex-wrap:wrap}}
textarea{font:inherit;border:1px solid #cbd7e3;border-radius:7px;padding:10px;min-height:70px;width:100%}.fields{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:14px;width:100%}.fields label{display:flex;flex-direction:column;gap:6px}.wide{width:100%}.notice{padding:12px;background:#e8f1fa;border-radius:7px;margin:12px 0}.actions{display:flex;gap:12px;flex-wrap:wrap}.metric{padding:12px;background:#f5f8fb;border-radius:8px}.metric b{display:block;font-size:18px;margin-top:6px}details form{min-width:230px;white-space:normal}td.notes{white-space:normal;min-width:180px}</style><header><div><b>FleetOps</b> <small> / Fleet & Maintenance Management</small></div><span>◉ Atlas Logistics · DEMO EDITION</span></header><nav>{% for key,label in [('dashboard','▦ Dashboard'),('fleet','▤ Fleet'),('alerts','⚠ Alerts'),('workshop','⚙ Workshop'),('preventive','✓ Preventive'),('schedule','▣ Schedule'),('history','◷ History')] %}<a class="{{'active' if view==key else ''}}" href="/{{key}}">{{label}}</a>{% endfor %}<a href="/export.xlsx">↓ Export Excel</a></nav><main><h1>{{'Vehicle details' if view=='vehicle' else view|capitalize}}</h1><p class="muted">Atlas Logistics / Sample data · 15-day inspection cycle · ±3 days tolerance</p>
{% for message in get_flashed_messages() %}<div class="notice">{{message}}</div>{% endfor %}{% if view=='dashboard' %}<div class="cards"><a class="card" href="/fleet">▤ Active fleet<strong>{{allrows|length}}</strong>Vehicles</a>{% for s in statuses %}<a class="card {{s.replace(' ','-')}}" href="/fleet?status={{s}}">{{['✓','◷','◴','⚠','—'][loop.index0]}} {{s}}<strong>{{counts[s]}}</strong>Vehicles</a>{% endfor %}</div><div class="grid"><section><h2>Maintenance frequency <small> / Last 90 days</small></h2>{% for p,n in ranks %}<div class="line"><a href="/vehicle?vehicle={{p}}">{{p}}</a><b>{{n}} services</b></div><div class="bar"><i style="width:{{100*n/ranks[0][1]}}%"></i></div>{% endfor %}</section><section><h2>Longest since inspection</h2>{% for r in waiting %}<div class="line"><a href="/vehicle?vehicle={{r.id}}">{{r.id}}</a><b>{{r.age}} days</b></div><div class="bar gold"><i style="width:{{100*r.age/([1, waiting[0].age]|max)}}%"></i></div>{% endfor %}</section></div>{% endif %}
{% if view in ['dashboard','fleet','alerts','preventive'] %}<section><h2>Fleet overview</h2><form><input name="q" placeholder="Search vehicle or model" value="{{q}}"><select name="kind"><option value="">All vehicle types</option>{% for k in ['Tractor','Rigid truck','Semi-trailer','Light truck'] %}<option {{'selected' if k==kind else ''}}>{{k}}</option>{% endfor %}</select><select name="status"><option value="">All statuses</option>{% for s in statuses %}<option {{'selected' if s==status else ''}}>{{s}}</option>{% endfor %}</select><button>Filter</button><a href="/{{view}}">Clear</a></form><table><tr><th>Vehicle / Model</th><th>Odometer</th><th>Last checklist</th><th>Cycle</th><th>Deadline</th><th>Time remaining</th><th>Status</th></tr>{% for r in rows %}<tr><td><div class="vehicle"><svg class="truck" viewBox="0 0 64 36" fill="currentColor">{% if r.kind=='Semi-trailer' %}<rect x="2" y="5" width="59" height="20" rx="2"/><path d="M8 25v7h4v-7"/><circle cx="44" cy="29" r="5"/><circle cx="56" cy="29" r="5"/>{% elif r.kind=='Tractor' %}<path d="M5 24h29V5h16l11 12v10H5z"/><path d="M39 9h9l8 9H39z" fill="#dcebf8"/><circle cx="14" cy="29" r="5"/><circle cx="48" cy="29" r="5"/>{% elif r.kind=='Light truck' %}<rect x="8" y="10" width="29" height="16" rx="2"/><path d="M39 12h10l10 10v4H39z"/><circle cx="17" cy="29" r="5"/><circle cx="49" cy="29" r="5"/>{% else %}<rect x="2" y="4" width="37" height="23" rx="3"/><path d="M41 10h12l9 10v7H41z"/><circle cx="10" cy="29" r="5"/><circle cx="23" cy="29" r="5"/><circle cx="49" cy="29" r="5"/>{% endif %}</svg><div><a href="/vehicle?vehicle={{r.id}}"><b>{{r.id}}</b></a><br><small>{{r.model}} · {{r.kind}}</small></div></div></td><td>{{'{:,}'.format(r.km)}} km</td><td>{{r.last or '—'}}</td><td>{{(r.age|string + ' days') if r.age is not none else '—'}}</td><td>{{r.due}}</td><td>{% if r.age is not none %}<span class="{{r.status.replace(' ','-')}}" style="color:var(--c)">{{18-r.age if r.age<=18 else r.age-18}} days {{'left' if r.age<=18 else 'overdue'}}</span>{% else %}—{% endif %}</td><td><span class="pill {{r.status.replace(' ','-')}}">{{r.status}}</span></td></tr>{% endfor %}</table></section>{% endif %}
{% if view=='vehicle' %}<section><a href="/fleet">← Back to fleet</a><div class="vehicle" style="margin:18px 0"><svg class="truck" viewBox="0 0 64 36" fill="currentColor">{% if detail.kind=='Semi-trailer' %}<rect x="2" y="5" width="59" height="20" rx="2"/><path d="M8 25v7h4v-7"/><circle cx="44" cy="29" r="5"/><circle cx="56" cy="29" r="5"/>{% elif detail.kind=='Tractor' %}<path d="M5 24h29V5h16l11 12v10H5z"/><path d="M39 9h9l8 9H39z" fill="#dcebf8"/><circle cx="14" cy="29" r="5"/><circle cx="48" cy="29" r="5"/>{% elif detail.kind=='Light truck' %}<rect x="8" y="10" width="29" height="16" rx="2"/><path d="M39 12h10l10 10v4H39z"/><circle cx="17" cy="29" r="5"/><circle cx="49" cy="29" r="5"/>{% else %}<rect x="2" y="4" width="37" height="23" rx="3"/><path d="M41 10h12l9 10v7H41z"/><circle cx="10" cy="29" r="5"/><circle cx="23" cy="29" r="5"/><circle cx="49" cy="29" r="5"/>{% endif %}</svg><div><h2 style="margin:0">{{detail.id}} · {{detail.model}}</h2><small>{{detail.kind}}</small></div><span class="pill {{detail.status.replace(' ','-')}}">{{detail.status}}</span></div><div class="fields"><div class="metric">Odometer<b>{{'{:,}'.format(detail.km)}} km</b></div><div class="metric">Last checklist<b>{{detail.last or 'No history'}}</b></div><div class="metric">Deadline<b>{{detail.due}}</b></div><div class="metric">Time remaining<b>{% if detail.age is not none %}{{18-detail.age if detail.age<=18 else detail.age-18}} days {{'left' if detail.age<=18 else 'overdue'}}{% else %}—{% endif %}</b></div></div><p class="actions"><a href="/schedule?vehicle={{detail.id}}">Schedule service →</a><a href="/workshop?vehicle={{detail.id}}">Open work order →</a></p></section><section><h2>Upcoming appointments</h2>{% for a in appointments if a.vehicle==detail.id and a.day>=today %}<p>{{a.day}} · {{a.note}}</p>{% else %}<p class="muted">No upcoming appointments.</p>{% endfor %}</section>{% endif %}
{% if view=='fleet' %}<section><h2>Add vehicle</h2><form method="post"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="action" value="vehicle"><input name="vehicle" placeholder="Vehicle ID" required><input name="model" placeholder="Model" required><select name="kind">{% for k in ['Tractor','Rigid truck','Semi-trailer','Light truck'] %}<option>{{k}}</option>{% endfor %}</select><input name="km" type="number" min="0" placeholder="Odometer" required><button>Add vehicle</button></form></section>{% endif %}
{% if view=='workshop' %}<div class="cards"><div class="card">Vehicles in workshop<strong>{{openjobs|map(attribute='vehicle')|unique|list|length}}</strong></div><div class="card">Awaiting parts (orders)<strong>{{openjobs|selectattr('state','equalto','Awaiting parts')|list|length}}</strong></div><div class="card Overdue">Release overdue (orders)<strong>{{openjobs|selectattr('expected')|selectattr('expected','lt',today)|list|length}}</strong></div></div>{% endif %}
{% if view in ['workshop','preventive','schedule','history','vehicle'] %}<section><h2>{{'Schedule inspection' if view=='schedule' else 'Open work order' if view=='workshop' else 'Register completed maintenance'}}</h2><form method="post"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="action" value="{{'schedule' if view=='schedule' else 'job'}}"><div class="fields">{% if view=='vehicle' %}<input type="hidden" name="vehicle" value="{{detail.id}}">{% else %}<label>Vehicle<select name="vehicle">{% for r in allrows %}<option {{'selected' if selected==r.id else ''}}>{{r.id}}</option>{% endfor %}</select></label>{% endif %}<label>{{'Entry date' if view=='workshop' else 'Service date'}}<input type="date" name="day" value="{{today}}" required></label>{% if view!='schedule' %}<label>Work order number<input name="wo" required maxlength="60" placeholder="e.g. WO-0200"></label><label>Service type<select name="service"><option>Checklist</option><option>Preventive</option><option>Corrective</option></select></label>{% endif %}{% if view=='workshop' %}<label>Expected release<input type="date" name="expected"></label>{% endif %}</div><label class="wide">Service notes<textarea name="note" required placeholder="Describe the service..."></textarea></label><button>Save record</button></form></section>{% endif %}
{% if view in ['workshop','history','vehicle'] %}<section><h2>{{'Open work orders' if view=='workshop' else 'Maintenance history'}}</h2><table><tr><th>Work order</th><th>Vehicle</th><th>Entry / service date</th><th>Service</th><th>Status</th>{% if view=='workshop' %}<th>Days open</th><th>Expected release</th>{% else %}<th>Completed</th>{% endif %}<th>Notes</th><th>Actions</th></tr>{% for j in jobs if (view!='workshop' or j.state!='Completed') and (not selected or j.vehicle==selected) %}<tr><td>{{j.wo}}</td><td><a href="/vehicle?vehicle={{j.vehicle}}">{{j.vehicle}}</a></td><td>{{j.day}}</td><td>{{j.service}}</td><td>{{j.state}}</td>{% if view=='workshop' %}<td>{{durations[j.id]}} days</td><td class="{{'Overdue' if j.expected and j.expected<today else ''}}" style="color:var(--c)">{{j.expected or 'Not set'}}</td>{% else %}<td>{{j.completed or '—'}}</td>{% endif %}<td class="notes">{{j.note}}</td><td>{% if j.state!='Completed' %}<details><summary>Edit</summary><form method="post"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="action" value="edit"><input type="hidden" name="job" value="{{j.id}}"><select name="state">{% for st in states %}<option {{'selected' if st==j.state else ''}}>{{st}}</option>{% endfor %}</select><label>Expected release<input type="date" name="expected" value="{{j.expected or ''}}"></label><textarea name="note" required>{{j.note}}</textarea><button>Update</button></form></details><form method="post" onsubmit="return confirm('Complete this work order?')"><input type="hidden" name="csrf" value="{{csrf}}"><input type="hidden" name="action" value="complete"><input type="hidden" name="job" value="{{j.id}}"><button>Complete</button></form>{% endif %}</td></tr>{% endfor %}</table></section>{% endif %}{% if view=='schedule' %}<section><h2>Upcoming appointments</h2><table><tr><th>Vehicle</th><th>Date</th><th>Notes</th></tr>{% for a in appointments %}<tr><td>{{a.vehicle}}</td><td>{{a.day}}</td><td>{{a.note}}</td></tr>{% endfor %}</table></section>{% endif %}</main><footer>FleetOps · Portfolio demonstration · All records are fictional</footer></html>'''
if __name__=='__main__': app.run(host='127.0.0.1',port=8080,debug=False)
