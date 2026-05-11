"""Device Engagement Metrics Test Results Tracker
Run: python lr_tracker_final.py
Open: http://127.0.0.1:5001
"""
from flask import Flask, request, redirect, url_for, Response, send_from_directory
import json, os, webbrowser, threading, re, smtplib, csv, io
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from datetime import datetime
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from markupsafe import escape

app = Flask(__name__)

# Use local paths for development, server paths for deployment
if os.environ.get("RENDER") or os.environ.get("DEPLOYED"):
    BASE_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "data")
    DB_FILE = os.path.join(BASE_DIR, "tracker_data.json")
    UPLOAD_FOLDER = os.path.join(BASE_DIR, "tracker_uploads")
else:
    DB_FILE = os.path.join(os.path.expanduser("~"), "Downloads", "tracker_data.json")
    UPLOAD_FOLDER = os.path.join(os.path.expanduser("~"), "Downloads", "tracker_uploads")

os.makedirs(UPLOAD_FOLDER, exist_ok=True)
os.makedirs(os.path.dirname(DB_FILE), exist_ok=True)

CATEGORIES = [
    "1P Device","3P FTV","AUCC OTAs","SMP/FTVe OTAs - FOS",
    "SMP/FTVe OTAs - VEGA","SMP/FTVe OTAs - AOSP",
    "Tablet OTAs","EReader OTAs","AMA OTAs"
]
CONFIDENTIAL_CATS = ["1P Device", "3P FTV"]
EXEC_STATUSES = ["Skipped", "Yet to Start", "In Progress", "Completed", "Blocked"]
COLOR_STATUSES = ["Green", "Yellow", "Red", "NA", "Blocked", "Yet to Start"]
TASK_TYPES = ["Planned", "Adhoc"]
JIRA_BASE = "https://issues.labcollab.net/browse/"
CATEGORY_WIKI = {
    "SMP/FTVe OTAs - AOSP": "https://wiki.labcollab.net/confluence/display/PELR/2026+-+FireTV+AOSP+Roadmap",
    "SMP/FTVe OTAs - VEGA": "https://wiki.labcollab.net/confluence/display/PELR/2026+-+FireTV+Vega+Roadmap",
    "SMP/FTVe OTAs - FOS": "https://wiki.labcollab.net/confluence/display/PELR/2026+-+FireTV+FOS+Roadmap",
    "AUCC OTAs": "https://wiki.labcollab.net/confluence/display/HOME/Echo+Software+OTA",
    "EReader OTAs": "https://wiki.labcollab.net/confluence/display/EINK/E-reader+Release+Timelines+-+2026#e-reader-releases-2538736",
}
TITLE = "Device Engagement Metrics Test Results : 2026 Device Launches &amp; Sys OTA"
NOTIFY_EMAIL = "mmvarshi@amazon.com"
SMTP_SERVER = "smtp.example.com"
SMTP_PORT = 25
FROM_EMAIL = "[email]"


def load_data():
    if os.path.exists(DB_FILE):
        with open(DB_FILE, "r") as f:
            return json.load(f)
    return {"entries": []}


def save_data(data):
    with open(DB_FILE, "w") as f:
        json.dump(data, f, indent=2)


def get_next_id(data):
    return 1 if not data["entries"] else max(e["id"] for e in data["entries"]) + 1


def build_entry(form, eid):
    return {
        "id": eid, "category": form["category"], "poc": form.get("poc",""),
        "device": form["device"], "task_type": form.get("task_type","Planned"),
        "sign_off_date": form.get("sign_off_date",""),
        "release": form.get("release",""), "release_link": form.get("release_link",""),
        "e2e_execution": form.get("e2e_execution","Skipped"),
        "pass_pct": form.get("pass_pct",""),
        "test_status": form.get("test_status","Green"),
        "bug_status": form.get("bug_status",""),
        "dshm_validation": form.get("dshm_validation","Green"),
        "beta_validation": form.get("beta_validation","Green"),
        "fnc_fca_validation": form.get("fnc_fca_validation","Green"),
        "automation_result": form.get("automation_result",""),
        "automation_files": [],
        "comments": form.get("comments",""),
        "created_at": datetime.now().isoformat()
    }


def send_notification(entry):
    try:
        subject = f"[DEM Tracker] New Entry: {entry['device']} - {entry['category']}"
        html = f"""<h3>DEM Tracker - New Entry Added</h3>
<table border="1" cellpadding="6" cellspacing="0" style="border-collapse:collapse;font-family:Arial;font-size:13px">
<tr><td><b>Device/OS</b></td><td>{entry['device']}</td></tr>
<tr><td><b>Category</b></td><td>{entry['category']}</td></tr>
<tr><td><b>Task Type</b></td><td>{entry.get('task_type','')}</td></tr>
<tr><td><b>Sign Off Date</b></td><td>{entry.get('sign_off_date','')}</td></tr>
<tr><td><b>Release</b></td><td>{entry.get('release','')}</td></tr>
<tr><td><b>E2E Execution</b></td><td>{entry['e2e_execution']}</td></tr>
<tr><td><b>PASS %</b></td><td>{entry['pass_pct']}</td></tr>
<tr><td><b>Test Status</b></td><td>{entry['test_status']}</td></tr>
<tr><td><b>Bug Status</b></td><td>{entry['bug_status'].replace(chr(10),'<br>')}</td></tr>
<tr><td><b>DSHM</b></td><td>{entry['dshm_validation']}</td></tr>
<tr><td><b>BETA</b></td><td>{entry['beta_validation']}</td></tr>
<tr><td><b>FNC/FCA</b></td><td>{entry['fnc_fca_validation']}</td></tr>
<tr><td><b>Automation</b></td><td>{entry.get('automation_result','')}</td></tr>
<tr><td><b>Comments</b></td><td>{linkify_bugs(entry.get('comments',''))}</td></tr>
</table>
<p style="color:#888;font-size:11px">Sent from DEM Tracker</p>"""
        msg = MIMEMultipart("alternative")
        msg["Subject"] = subject
        msg["From"] = FROM_EMAIL
        msg["To"] = NOTIFY_EMAIL
        msg.attach(MIMEText(html, "html"))
        with smtplib.SMTP(SMTP_SERVER, SMTP_PORT, timeout=10) as server:
            server.sendmail(FROM_EMAIL, [NOTIFY_EMAIL], msg.as_string())
        print(f"Email sent: {subject}")
    except Exception as e:
        print(f"Email failed (non-blocking): {e}")


TCORP_BASE = "https://t.corp.amazon.com/"


def linkify_bugs(text):
    escaped = str(escape(text))
    def rep_jira(m):
        return f'<a href="{JIRA_BASE}{m.group(1)}" target="_blank" style="color:#1565c0">{m.group(1)}</a>'
    def rep_tcorp(m):
        return f'<a href="{TCORP_BASE}{m.group(1)}" target="_blank" style="color:#1565c0">{m.group(1)}</a>'
    escaped = re.sub(r'\b(D\d{6,})\b', rep_tcorp, escaped)
    escaped = re.sub(r'\b([A-Z][A-Z0-9_]+-\d+)\b', rep_jira, escaped)
    return escaped.replace('\n', '<br>')


def make_release_link(release, link):
    r = str(escape(release))
    return f'<a href="{escape(link)}" target="_blank" style="color:#1565c0">{r}</a>' if link else r


def sel(options, selected="", blank_label="-- Select --"):
    html = f'<option value="">{blank_label}</option>'
    html += "".join(f'<option value="{o}"{" selected" if o==selected else ""}>{o}</option>' for o in options)
    return html


CSS = """*{box-sizing:border-box;margin:0;padding:0}body{font-family:-apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,sans-serif;background:#f5f6fa;color:#333}.header{background:#1a237e;color:#fff;padding:16px 24px;display:flex;justify-content:space-between;align-items:center}.header h1{font-size:1.1rem}.header a{color:#fff;text-decoration:none;background:rgba(255,255,255,.15);padding:8px 18px;border-radius:6px;font-size:.85rem;margin-left:8px}.header a:hover{background:rgba(255,255,255,.25)}.container{max-width:100%;margin:0 auto;padding:20px 16px}.color-green{background:#4caf50;color:#fff}.color-yellow{background:#ff9800;color:#fff}.color-red{background:#f44336;color:#fff}.color-na{background:#9e9e9e;color:#fff}.sp{display:inline-block;padding:4px 14px;border-radius:12px;font-size:.75rem;font-weight:600}.exec-completed{color:#2e7d32;font-weight:600}.exec-in-progress{color:#e65100;font-weight:600}.exec-blocked{color:#7b1fa2;font-weight:600}.exec-skipped{color:#757575;font-weight:600}.exec-yet-to-start{color:#757575;font-weight:600}.color-blocked{background:#7b1fa2;color:#fff}.color-yet-to-start{background:#757575;color:#fff}.cs{margin-bottom:24px}.ct{font-size:1rem;font-weight:700;color:#1a237e;padding:8px 14px;background:#fff;border-left:4px solid #1a237e;border-radius:4px;margin-bottom:8px;display:flex;align-items:center;gap:10px}.conf{background:#c62828;color:#fff;font-size:.68rem;padding:2px 10px;border-radius:10px;font-weight:600}table{width:100%;border-collapse:collapse;background:#fff;border-radius:8px;overflow:hidden;box-shadow:0 1px 4px rgba(0,0,0,.06);font-size:.82rem}th{background:#e8eaf6;color:#1a237e;padding:10px;text-align:center;font-weight:600;font-size:.76rem}td{padding:9px 10px;border-top:1px solid #eee;text-align:center;vertical-align:middle;word-wrap:break-word;overflow-wrap:break-word}td:first-child{text-align:left;font-weight:600}td:nth-child(2){text-align:left;word-wrap:break-word;overflow-wrap:break-word}tr:hover td{background:#f8f9ff}.device-header:hover td{background:#e3f2fd!important}.device-header td{border-top:2px solid #c5cae9}.em{color:#aaa;font-style:italic;padding:14px;text-align:center;background:#fff;border-radius:8px}.btn{padding:4px 10px;border-radius:4px;font-size:.75rem;text-decoration:none;cursor:pointer;border:none}.btn-edit{background:#fff3e0;color:#e65100}.btn-delete{background:#ffebee;color:#c62828}.btn-view{background:#e3f2fd;color:#1565c0}.btn:hover{opacity:.8}.fb{margin-bottom:16px;display:flex;gap:10px;flex-wrap:wrap;align-items:center;background:#fff;padding:14px 16px;border-radius:8px;box-shadow:0 1px 4px rgba(0,0,0,.06)}.fb input{padding:8px 14px;border:1px solid #ddd;border-radius:6px;font-size:.85rem;min-width:180px;flex:1}.fb input[type="date"]{min-width:130px;flex:none}.fb select{padding:8px 10px;border:1px solid #ddd;border-radius:6px;font-size:.82rem;background:#fff;cursor:pointer}.fb select:focus,.fb input:focus{border-color:#1a237e;outline:none}.fl{font-size:.72rem;font-weight:600;color:#888}.rb{padding:8px 14px;background:#ffebee;color:#c62828;border:none;border-radius:6px;font-size:.8rem;cursor:pointer;font-weight:600}.rb:hover{background:#ffcdd2}.fc{font-size:.78rem;color:#666;margin-left:auto}.bc{font-size:.76rem;max-width:200px;text-align:left;line-height:1.5}.fw{max-width:750px;margin:30px auto;padding:0 16px}.fc2{background:#fff;border-radius:10px;padding:28px;box-shadow:0 2px 8px rgba(0,0,0,.08)}.fg{margin-bottom:14px}.fg label{display:block;font-weight:600;margin-bottom:5px;font-size:.88rem;color:#444}.fg input,.fg select,.fg textarea{width:100%;padding:9px 12px;border:1px solid #ddd;border-radius:6px;font-size:.92rem;font-family:inherit}.fg textarea{min-height:70px;resize:vertical}.fg .hint{font-size:.73rem;color:#999;margin-top:3px}.fg input:focus,.fg select:focus,.fg textarea:focus{border-color:#1a237e;outline:none}.g2{display:grid;grid-template-columns:1fr 1fr;gap:14px}.g3{display:grid;grid-template-columns:1fr 1fr 1fr;gap:14px}.sl{font-size:.95rem;font-weight:700;color:#1a237e;margin:20px 0 10px;padding-bottom:6px;border-bottom:2px solid #e8eaf6}.fa{display:flex;gap:10px;margin-top:20px}.fa button{padding:10px 28px;border:none;border-radius:6px;font-size:.95rem;cursor:pointer;font-weight:600;background:#1a237e;color:#fff}.fa button:hover{background:#0d1257}.fa a{padding:10px 28px;background:#eee;color:#555;text-decoration:none;border-radius:6px;font-weight:600}.dw{max-width:850px;margin:30px auto;padding:0 16px}.dc{background:#fff;border-radius:10px;padding:24px;box-shadow:0 2px 8px rgba(0,0,0,.08)}.df{margin-bottom:14px}.df .dl{font-weight:600;font-size:.82rem;color:#666;margin-bottom:3px}.df .dv{font-size:.92rem;line-height:1.6;white-space:pre-wrap}"""


def pg(title, body):
    return f'<!DOCTYPE html><html lang="en"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1.0"><title>{title}</title><style>{CSS}</style></head><body>{body}</body></html>'


def sp(val):
    return f'<span class="sp color-{val.lower().replace(" ","-")}">{escape(val)}</span>'


def es(val):
    return f'<span class="exec-{val.lower().replace(" ","-")}">{escape(val)}</span>'


def _parse_signoff(x):
    d = x.get("sign_off_date","")
    try:
        return datetime.strptime(d, "%m/%d/%Y")
    except Exception:
        return datetime.min


@app.route("/")
def index():
    data = load_data()
    grouped = {}
    for cat in CATEGORIES:
        ce = [e for e in data["entries"] if e.get("category") == cat]
        ce.sort(key=_parse_signoff, reverse=True)
        grouped[cat] = ce
    all_rel = sorted(set(e.get('release','') for e in data["entries"] if e.get('release','')))
    co = ''.join(f'<option value="{c}">{c}</option>' for c in CATEGORIES)
    eo = ''.join(f'<option value="{s}">{s}</option>' for s in EXEC_STATUSES)
    to = ''.join(f'<option value="{s}">{s}</option>' for s in COLOR_STATUSES)
    ro = ''.join(f'<option value="{r}">{r}</option>' for r in all_rel)
    tto = ''.join(f'<option value="{t}">{t}</option>' for t in TASK_TYPES)
    body = f'''<div class="header"><h1>{TITLE}</h1><div><a href="/add">+ Add Entry</a><a href="#" onclick="exportCSV();return false;">&#128229; Export Excel</a><a href="#" onclick="emailReport();return false;">&#128231; Email</a></div></div><div class="container"><div class="fb"><input type="text" id="fD" placeholder="Search device/OS..." oninput="af()"><div><div class="fl">Category</div><select id="fC" onchange="af()"><option value="">All</option>{co}</select></div><div><div class="fl">Release</div><select id="fR" onchange="af()"><option value="">All</option>{ro}</select></div><div><div class="fl">Execution</div><select id="fE" onchange="af()"><option value="">All</option>{eo}</select></div><div><div class="fl">Task Type</div><select id="fTT" onchange="af()"><option value="">All</option>{tto}</select></div><div><div class="fl">Test Status</div><select id="fT" onchange="af()"><option value="">All</option>{to}</select></div><div><div class="fl">From Date</div><input type="date" id="fDF" onchange="af()"></div><div><div class="fl">To Date</div><input type="date" id="fDT" onchange="af()"></div><button class="rb" onclick="rf()">Reset</button><span class="fc" id="fc"></span></div>'''
    for cat, entries in grouped.items():
        cf = '<span class="conf">CONFIDENTIAL</span>' if cat in CONFIDENTIAL_CATS else ''
        wiki = CATEGORY_WIKI.get(cat, "")
        cat_label = f'<a href="{wiki}" target="_blank" style="color:#1a237e;text-decoration:none">{cat}</a>' if wiki else cat
        body += f'<div class="cs" data-cat="{cat}"><div class="ct">{cat_label} {cf}</div>'
        if entries:
            body += '<table style="table-layout:fixed;width:100%"><colgroup><col style="width:7%"><col style="width:9%"><col style="width:5%"><col style="width:7%"><col style="width:10%"><col style="width:6%"><col style="width:5%"><col style="width:6%"><col style="width:10%"><col style="width:6%"><col style="width:6%"><col style="width:6%"><col style="width:5%"><col style="width:12%"></colgroup><tbody>'
            # Group entries by device within category
            from collections import OrderedDict
            device_groups = OrderedDict()
            for e in entries:
                dev = e.get('device','')
                if dev not in device_groups:
                    device_groups[dev] = []
                device_groups[dev].append(e)
            for dev, dev_entries in device_groups.items():
                dev_id = f"dg_{cat.replace(' ','_').replace('/','_')}_{dev.replace(' ','_').replace('/','_')}"
                body += f'<tr class="device-header" onclick="toggleDev(\'{dev_id}\')" style="cursor:pointer;background:#f0f4ff"><td colspan="14" style="text-align:left;font-weight:700;font-size:.85rem;padding:10px 14px;color:#1a237e"><span id="arrow_{dev_id}" style="display:inline-block;transition:transform .2s;transform:rotate(0deg)">&#9654;</span> {escape(dev)} <span style="font-weight:400;color:#888;font-size:.75rem">({len(dev_entries)} releases)</span></td></tr>'
                body += f'<tr class="{dev_id}" style="display:none"><th style="background:#e8eaf6;color:#1a237e;padding:8px;text-align:center;font-weight:600;font-size:.76rem">POC</th><th style="background:#e8eaf6;color:#1a237e;padding:8px;text-align:left;font-weight:600;font-size:.76rem">Device/OS</th><th style="background:#e8eaf6;color:#1a237e;padding:8px;text-align:center;font-weight:600;font-size:.76rem">Task Type</th><th style="background:#e8eaf6;color:#1a237e;padding:8px;text-align:center;font-weight:600;font-size:.76rem">Sign Off Date</th><th style="background:#e8eaf6;color:#1a237e;padding:8px;text-align:center;font-weight:600;font-size:.76rem">Release</th><th style="background:#e8eaf6;color:#1a237e;padding:8px;text-align:center;font-weight:600;font-size:.76rem">E2E Execution</th><th style="background:#e8eaf6;color:#1a237e;padding:8px;text-align:center;font-weight:600;font-size:.76rem">PASS %</th><th style="background:#e8eaf6;color:#1a237e;padding:8px;text-align:center;font-weight:600;font-size:.76rem">Test Status</th><th style="background:#e8eaf6;color:#1a237e;padding:8px;text-align:center;font-weight:600;font-size:.76rem">Bug Status</th><th style="background:#e8eaf6;color:#1a237e;padding:8px;text-align:center;font-weight:600;font-size:.76rem">DSHM</th><th style="background:#e8eaf6;color:#1a237e;padding:8px;text-align:center;font-weight:600;font-size:.76rem">BETA</th><th style="background:#e8eaf6;color:#1a237e;padding:8px;text-align:center;font-weight:600;font-size:.76rem">FNC/FCA</th><th style="background:#e8eaf6;color:#1a237e;padding:8px;text-align:center;font-weight:600;font-size:.76rem">Automation</th><th style="background:#e8eaf6;color:#1a237e;padding:8px;text-align:center;font-weight:600;font-size:.76rem">Actions</th></tr>'
                for e in dev_entries:
                    eid = e["id"]
                    rl = make_release_link(e.get('release',''), e.get('release_link',''))
                    raw_date = e.get('sign_off_date','')
                    iso_date = ''
                    if raw_date:
                        try:
                            iso_date = datetime.strptime(raw_date, '%m/%d/%Y').strftime('%Y-%m-%d')
                        except Exception:
                            iso_date = ''
                    body += f'''<tr class="er {dev_id}" data-d="{escape(e['device'].lower())}" data-cat="{escape(e['category'])}" data-rel="{escape(e.get('release',''))}" data-exec="{escape(e['e2e_execution'])}" data-ts="{escape(e['test_status'])}" data-tt="{escape(e.get('task_type',''))}" data-date="{iso_date}" style="display:none"><td style="font-size:.78rem;min-width:100px">{escape(e.get('poc',''))}</td><td>{escape(e['device'])}</td><td>{escape(e.get('task_type',''))}</td><td>{escape(e.get('sign_off_date',''))}</td><td>{rl}</td><td>{es(e['e2e_execution'])}</td><td>{escape(e['pass_pct'])}</td><td>{sp(e['test_status'])}</td><td class="bc">{linkify_bugs(e['bug_status'])}</td><td>{sp(e['dshm_validation'])}</td><td>{sp(e['beta_validation'])}</td><td>{sp(e['fnc_fca_validation'])}</td><td style="font-size:.78rem">{escape(e.get('automation_result',''))}</td><td style="white-space:nowrap;padding-right:16px"><a href="/view/{eid}" class="btn btn-view">View</a> <a href="/edit/{eid}" class="btn btn-edit">Edit</a> <form style="display:inline" method="POST" action="/delete/{eid}" onsubmit="return confirm('Delete?')"><button class="btn btn-delete">Del</button></form></td></tr>'''
            body += '</tbody></table>'
        else:
            body += '<div class="em">No entries yet.</div>'
        body += '</div>'
    body += '''</div><script>var expandedGroups={};function toggleDev(id){var rows=document.querySelectorAll('.'+id);var arrow=document.getElementById('arrow_'+id);if(expandedGroups[id]){rows.forEach(function(r){r.style.display='none';});arrow.style.transform='rotate(0deg)';expandedGroups[id]=false;}else{rows.forEach(function(r){r.style.display='';});arrow.style.transform='rotate(90deg)';expandedGroups[id]=true;}}function af(){var q=document.getElementById('fD').value.toLowerCase(),cat=document.getElementById('fC').value,rel=document.getElementById('fR').value,exec=document.getElementById('fE').value,tt=document.getElementById('fTT').value,ts=document.getElementById('fT').value,df=document.getElementById('fDF').value,dt=document.getElementById('fDT').value,total=0,shown=0;document.querySelectorAll('.er').forEach(function(r){total++;var dd=r.getAttribute('data-date')||'';var dateOk=(!df||dd>=df)&&(!dt||dd<=dt);var ok=(!q||r.getAttribute('data-d').includes(q))&&(!cat||r.getAttribute('data-cat')===cat)&&(!rel||r.getAttribute('data-rel')===rel)&&(!exec||r.getAttribute('data-exec')===exec)&&(!tt||r.getAttribute('data-tt')===tt)&&(!ts||r.getAttribute('data-ts')===ts)&&dateOk;if(ok){r.setAttribute('data-match','1');shown++;}else{r.setAttribute('data-match','0');r.style.display='none';}});document.querySelectorAll('.device-header').forEach(function(h){var next=h.nextElementSibling;var hasMatch=false;while(next&&!next.classList.contains('device-header')){if(next.classList.contains('er')&&next.getAttribute('data-match')==='1')hasMatch=true;next=next.nextElementSibling;}h.style.display=hasMatch?'':'none';});document.querySelectorAll('.cs').forEach(function(s){var headers=s.querySelectorAll('.device-header');var hasVisible=false;headers.forEach(function(h){if(h.style.display!=='none')hasVisible=true;});s.style.display=hasVisible?'':'none';});document.getElementById('fc').textContent='Showing '+shown+' of '+total;}function rf(){['fD','fC','fR','fE','fTT','fT','fDF','fDT'].forEach(function(id){document.getElementById(id).value='';});document.querySelectorAll('.cs').forEach(function(s){s.style.display='';});document.querySelectorAll('.device-header').forEach(function(h){h.style.display='';});document.querySelectorAll('.er').forEach(function(r){r.style.display='none';r.setAttribute('data-match','1');});expandedGroups={};document.querySelectorAll('[id^="arrow_"]').forEach(function(a){a.style.transform='rotate(0deg)';});document.getElementById('fc').textContent='';}function exportCSV(){var df=document.getElementById('fDF').value,dt=document.getElementById('fDT').value;if(!df&&!dt){if(!confirm('No date range selected. Export ALL entries?'))return;}window.location='/export_csv?from='+encodeURIComponent(df)+'&to='+encodeURIComponent(dt)+'&cat='+encodeURIComponent(document.getElementById('fC').value)+'&device='+encodeURIComponent(document.getElementById('fD').value)+'&release='+encodeURIComponent(document.getElementById('fR').value)+'&exec='+encodeURIComponent(document.getElementById('fE').value)+'&tt='+encodeURIComponent(document.getElementById('fTT').value)+'&ts='+encodeURIComponent(document.getElementById('fT').value);}function emailReport(){var df=document.getElementById('fDF').value,dt=document.getElementById('fDT').value;if(!df&&!dt){if(!confirm('No date range selected. Email ALL entries?'))return;}var params='from='+encodeURIComponent(df)+'&to='+encodeURIComponent(dt)+'&cat='+encodeURIComponent(document.getElementById('fC').value)+'&device='+encodeURIComponent(document.getElementById('fD').value)+'&release='+encodeURIComponent(document.getElementById('fR').value)+'&exec='+encodeURIComponent(document.getElementById('fE').value)+'&tt='+encodeURIComponent(document.getElementById('fTT').value)+'&ts='+encodeURIComponent(document.getElementById('fT').value);window.open('/email_report?'+params,'_blank');}</script>'''
    return pg("DEM Test Results Tracker", body)


@app.route("/view/<int:eid>")
def view_entry(eid):
    data = load_data()
    entry = next((e for e in data["entries"] if e["id"] == eid), None)
    if not entry:
        return "Not found", 404
    rl = make_release_link(entry.get('release',''), entry.get('release_link',''))
    attach_html = " ".join(
        f'<a href="/uploads/{afn}" target="_blank" style="color:#1565c0;display:block;margin:2px 0">{afn}</a>'
        for afn in entry.get("automation_files", [])
    ) or "No attachments"
    body = f'''<div class="header"><h1>{escape(entry['device'])} - Details</h1><div><a href="/edit/{eid}">Edit</a><a href="/">&#8592; Back</a></div></div><div class="dw"><div class="dc"><div class="df"><div class="dl">Category</div><div class="dv">{escape(entry['category'])}</div></div><div class="df"><div class="dl">POC</div><div class="dv">{escape(entry.get('poc','') or 'N/A')}</div></div><div class="df"><div class="dl">Device/OS</div><div class="dv">{escape(entry['device'])}</div></div><div class="df"><div class="dl">Task Type</div><div class="dv">{escape(entry.get('task_type',''))}</div></div><div class="df"><div class="dl">Sign Off Date</div><div class="dv">{escape(entry.get('sign_off_date','') or 'N/A')}</div></div><div class="df"><div class="dl">Release</div><div class="dv">{rl or 'N/A'}</div></div><div class="df"><div class="dl">E2E Execution</div><div class="dv">{es(entry['e2e_execution'])}</div></div><div class="df"><div class="dl">PASS %</div><div class="dv">{escape(entry['pass_pct'])}</div></div><div class="df"><div class="dl">Test Status</div><div class="dv">{sp(entry['test_status'])}</div></div><div class="df"><div class="dl">Bug Status</div><div class="dv">{linkify_bugs(entry['bug_status'])}</div></div><div class="df"><div class="dl">DSHM</div><div class="dv">{sp(entry['dshm_validation'])}</div></div><div class="df"><div class="dl">BETA</div><div class="dv">{sp(entry['beta_validation'])}</div></div><div class="df"><div class="dl">FNC/FCA</div><div class="dv">{sp(entry['fnc_fca_validation'])}</div></div><div class="df"><div class="dl">Automation</div><div class="dv">{escape(entry.get('automation_result','') or 'N/A')}</div></div><div class="df"><div class="dl">Attachments</div><div class="dv">{attach_html}</div></div><div class="df"><div class="dl">Comments</div><div class="dv">{linkify_bugs(entry.get('comments','') or 'No comments')}</div></div></div></div>'''
    return pg(f"{entry['device']} - Details", body)


def render_form(entry, action):
    e = entry or {}
    attach_form_html = ""
    for afn in [x for x in (e.get("automation_files") or []) if x and x.strip()]:
        eid_val = e.get("id", "")
        attach_form_html += '<div style="margin-top:4px;font-size:.82rem;display:flex;align-items:center;gap:6px" id="att_' + afn + '"><a href="/uploads/' + afn + '" target="_blank" style="color:#1565c0">' + afn + '</a><button type="button" onclick="delAtt(' + str(eid_val) + ',&apos;' + afn + '&apos;)" style="background:#ffebee;color:#c62828;border:none;border-radius:3px;padding:1px 6px;cursor:pointer;font-size:.75rem">&#10005;</button></div>'
    body = f'''<div class="header"><h1>{action} Entry</h1><div><a href="/">&#8592; Back</a></div></div><div class="fw"><div class="fc2"><form method="POST" id="ef" enctype="multipart/form-data"><div class="sl">Basic Info</div><div class="g2"><div class="fg"><label>Category *</label><select name="category" id="catSel" required>{sel(CATEGORIES, e.get('category',''))}</select></div><div class="fg"><label>POC (User ID)</label><input type="text" name="poc" placeholder="e.g. mmvarshi" value="{escape(e.get('poc',''))}"></div><div class="fg"><label>Device/OS Name *</label><input type="text" name="device" required placeholder="e.g. Calypso / FOS14" value="{escape(e.get('device',''))}"></div><div class="fg"><label>Task Type *</label><select name="task_type" required>{sel(TASK_TYPES, e.get('task_type','Planned'))}</select></div><div class="fg"><label>Sign Off Date *</label><input type="text" name="sign_off_date" required placeholder="e.g. 03/27/2026" value="{escape(e.get('sign_off_date',''))}"></div></div><div class="sl">Release</div><div class="g2"><div class="fg"><label>Release Name *</label><input type="text" name="release" required placeholder="e.g. Streamline-16 Factory GM" value="{escape(e.get('release',''))}"></div><div class="fg"><label>Release Link (TestRail URL) *</label><input type="url" name="release_link" id="relLink" required placeholder="https://testrail.labcollab.net/..." value="{escape(e.get('release_link',''))}"><div class="hint">Paste TestRail URL</div></div></div><div class="sl">Test Status</div><div class="g3"><div class="fg"><label>E2E Execution *</label><select name="e2e_execution" id="e2eSel" required>{sel(EXEC_STATUSES, e.get('e2e_execution',''))}</select></div><div class="fg"><label>PASS % *</label><input type="text" name="pass_pct" id="passPct" required placeholder="e.g. 93%" value="{escape(e.get('pass_pct',''))}"></div><div class="fg"><label>Test Status *</label><select name="test_status" id="testSel" required>{sel(COLOR_STATUSES, e.get('test_status',''))}</select></div></div><div class="sl">Bug Status</div><div class="fg"><label>Bug Status *</label><textarea name="bug_status" id="bugStatus" required placeholder="One bug per line:&#10;DEM-1234&#10;DEM-5678">{escape(e.get('bug_status',''))}</textarea><div class="hint">Bug IDs become clickable Jira links</div></div><div class="sl">Validation Status</div><div class="g3"><div class="fg"><label>DSHM *</label><select name="dshm_validation" id="dshmSel" required>{sel(COLOR_STATUSES, e.get('dshm_validation',''))}</select></div><div class="fg"><label>BETA *</label><select name="beta_validation" id="betaSel" required>{sel(COLOR_STATUSES, e.get('beta_validation',''))}</select></div><div class="fg"><label>FNC/FCA *</label><select name="fnc_fca_validation" id="fncSel" required>{sel(COLOR_STATUSES, e.get('fnc_fca_validation',''))}</select></div></div><div class="sl">Automation Result</div><div class="fg"><label>Automation Result *</label><textarea name="automation_result" id="autoResult" required placeholder="e.g. 45/50 passed">{escape(e.get('automation_result',''))}</textarea></div><div class="fg"><label>Automation Attachments</label><input type="file" name="automation_file" multiple accept=".pdf,.png,.jpg,.jpeg,.xlsx,.xls,.csv,.doc,.docx,.txt,.zip,.html,.htm"><div class="hint">Optional: attach up to 12 files. New files are added to existing ones.</div><div id="existingFiles">{attach_form_html}</div></div><div class="sl">Comments</div><div class="fg"><label>Comments *</label><textarea name="comments" id="commentsTa" required placeholder="Notes...">{escape(e.get('comments',''))}</textarea></div><div class="fa"><button type="submit" id="sb" disabled style="opacity:.5;cursor:not-allowed">&#128190; Save</button><a href="/">Cancel</a></div></form><script>!function(){{var f=document.getElementById('ef'),b=document.getElementById('sb');var e2eSel=document.getElementById('e2eSel');var dshmSel=document.getElementById('dshmSel'),betaSel=document.getElementById('betaSel'),fncSel=document.getElementById('fncSel');var testSel=document.getElementById('testSel');var passPct=document.getElementById('passPct'),bugStatus=document.getElementById('bugStatus');var autoResult=document.getElementById('autoResult'),commentsTa=document.getElementById('commentsTa');function autoFillYTS(){{var v=e2eSel.value;if(v==='Skipped'){{dshmSel.value='NA';betaSel.value='NA';fncSel.value='NA';testSel.value='NA';passPct.value='N/A';bugStatus.value='N/A';autoResult.value='N/A';document.getElementById('relLink').value='N/A';commentsTa.value='';}}else if(v==='Yet to Start'){{dshmSel.value='Yet to Start';betaSel.value='Yet to Start';fncSel.value='Yet to Start';testSel.value='Yet to Start';passPct.value='N/A';bugStatus.value='N/A';autoResult.value='N/A';commentsTa.value='Yet to start';}}else if(v==='In Progress'){{dshmSel.value='Yet to Start';betaSel.value='Yet to Start';fncSel.value='Yet to Start';testSel.value='Yellow';}}toggleRequired();c();}}var skipFields=['passPct','bugStatus','autoResult','testSel','dshmSel','betaSel','fncSel','relLink'];function toggleRequired(){{var isSkip=e2eSel.value==='Skipped';skipFields.forEach(function(id){{document.getElementById(id).required=!isSkip;}});var rl=document.getElementById('relLink');rl.type=isSkip?'text':'url';}}e2eSel.addEventListener('change',autoFillYTS);function c(){{var ok=true;f.querySelectorAll('[required]').forEach(function(i){{if(!i.value||!i.value.trim())ok=false}});b.disabled=!ok;b.style.opacity=ok?'1':'.5';b.style.cursor=ok?'pointer':'not-allowed'}}f.addEventListener('input',c);f.addEventListener('change',c);f.addEventListener('keyup',c);setTimeout(function(){{toggleRequired();c();}},50);}}();function delAtt(eid,fn){{if(!confirm('Delete '+fn+'?'))return;fetch('/delete_attachment/'+eid+'/'+fn,{{method:'POST'}}).then(function(r){{if(r.ok){{var el=document.getElementById('att_'+fn);if(el)el.remove();}}else{{alert('Failed to delete');}}}}).catch(function(){{alert('Error deleting file');}});}}</script></div></div>'''
    return pg(f"{action} Entry", body)


@app.route("/add", methods=["GET", "POST"])
def add_entry():
    if request.method == "POST":
        data = load_data()
        entry = build_entry(request.form, get_next_id(data))
        files = request.files.getlist("automation_file")
        saved = []
        for f in files:
            if f and f.filename:
                safe_name = f"{entry['id']}_{f.filename}"
                f.save(os.path.join(UPLOAD_FOLDER, safe_name))
                saved.append(safe_name)
        entry["automation_files"] = saved
        data["entries"].append(entry)
        save_data(data)
        threading.Thread(target=send_notification, args=(entry,), daemon=True).start()
        return redirect(url_for("index"))
    return render_form(None, "Add")


@app.route("/edit/<int:eid>", methods=["GET", "POST"])
def edit_entry(eid):
    data = load_data()
    entry = next((e for e in data["entries"] if e["id"] == eid), None)
    if not entry:
        return "Not found", 404
    if request.method == "POST":
        updated = build_entry(request.form, eid)
        updated["created_at"] = entry.get("created_at", "")
        updated["updated_at"] = datetime.now().isoformat()
        files = request.files.getlist("automation_file")
        saved = []
        for f in files:
            if f and f.filename and f.filename.strip():
                safe_name = f"{eid}_{f.filename}"
                f.save(os.path.join(UPLOAD_FOLDER, safe_name))
                saved.append(safe_name)
        existing = entry.get("automation_files", [])
        if not existing and entry.get("automation_file"):
            existing = [entry["automation_file"]]
        combined = existing + saved
        updated["automation_files"] = combined[:12]
        data["entries"] = [updated if e["id"] == eid else e for e in data["entries"]]
        save_data(data)
        return redirect(url_for("index"))
    return render_form(entry, "Edit")


@app.route("/delete/<int:eid>", methods=["POST"])
def delete_entry(eid):
    data = load_data()
    data["entries"] = [e for e in data["entries"] if e["id"] != eid]
    save_data(data)
    return redirect(url_for("index"))


@app.route("/export_csv")
def export_csv():
    data = load_data()
    entries = data["entries"]
    # Read filter params
    date_from = request.args.get("from", "")
    date_to = request.args.get("to", "")
    cat = request.args.get("cat", "")
    device_q = request.args.get("device", "").lower()
    release = request.args.get("release", "")
    exec_status = request.args.get("exec", "")
    task_type = request.args.get("tt", "")
    test_status = request.args.get("ts", "")

    filtered = []
    for e in entries:
        # Convert sign_off_date (MM/DD/YYYY) to ISO for comparison
        iso_date = ""
        raw_date = e.get("sign_off_date", "")
        if raw_date:
            try:
                iso_date = datetime.strptime(raw_date, "%m/%d/%Y").strftime("%Y-%m-%d")
            except Exception:
                iso_date = ""
        if date_from and iso_date < date_from:
            continue
        if date_to and iso_date > date_to:
            continue
        if cat and e.get("category", "") != cat:
            continue
        if device_q and device_q not in e.get("device", "").lower():
            continue
        if release and e.get("release", "") != release:
            continue
        if exec_status and e.get("e2e_execution", "") != exec_status:
            continue
        if task_type and e.get("task_type", "") != task_type:
            continue
        if test_status and e.get("test_status", "") != test_status:
            continue
        filtered.append(e)

    # Sort by sign_off_date
    filtered.sort(key=_parse_signoff, reverse=True)

    # Build Excel
    wb = Workbook()
    ws = wb.active
    ws.title = "DEM Tracker"
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="1A237E", end_color="1A237E", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin")
    )
    link_font = Font(color="1565C0", underline="single")

    headers = ["Category", "POC", "Device/OS", "Task Type", "Sign Off Date",
               "Release", "E2E Execution", "PASS %", "Test Status",
               "Bug Status", "DSHM", "BETA", "FNC/FCA", "Automation Result", "Comments"]
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border

    for row_idx, e in enumerate(filtered, 2):
        vals = [
            e.get("category", ""), e.get("poc", ""), e.get("device", ""),
            e.get("task_type", ""), e.get("sign_off_date", ""),
            e.get("release", ""), e.get("e2e_execution", ""),
            e.get("pass_pct", ""), e.get("test_status", ""),
            e.get("bug_status", ""), e.get("dshm_validation", ""),
            e.get("beta_validation", ""), e.get("fnc_fca_validation", ""),
            e.get("automation_result", ""), e.get("comments", ""),
        ]
        for col, v in enumerate(vals, 1):
            cell = ws.cell(row=row_idx, column=col, value=v)
            cell.alignment = cell_align if col != 3 else left_align
            cell.border = thin_border
        # Hyperlink Release column
        rel_link = e.get("release_link", "")
        if rel_link and rel_link not in ("", "N/A"):
            cell = ws.cell(row=row_idx, column=6)
            cell.hyperlink = rel_link
            cell.font = link_font
        # Hyperlink bug IDs in Bug Status
        bug_text = e.get("bug_status", "")
        if bug_text and bug_text != "N/A":
            jira_ids = re.findall(r"\b([A-Z][A-Z0-9_]+-\d+)\b", bug_text)
            tcorp_ids = re.findall(r"\b(D\d{6,})\b", bug_text)
            if jira_ids:
                cell = ws.cell(row=row_idx, column=10)
                cell.hyperlink = JIRA_BASE + jira_ids[0]
                cell.font = link_font
            elif tcorp_ids:
                cell = ws.cell(row=row_idx, column=10)
                cell.hyperlink = TCORP_BASE + tcorp_ids[0]
                cell.font = link_font

    # Column widths
    for i, w in enumerate([14, 10, 18, 10, 12, 24, 13, 8, 11, 22, 8, 8, 9, 16, 22], 1):
        ws.column_dimensions[chr(64 + i)].width = w
    ws.freeze_panes = "A2"

    fname = "DEM_Tracker"
    if date_from:
        fname += f"_from_{date_from}"
    if date_to:
        fname += f"_to_{date_to}"
    fname += ".xlsx"

    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return Response(
        output.getvalue(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={fname}"}
    )


@app.route("/email_report")
def email_report():
    from flask import jsonify
    data = load_data()
    entries = data["entries"]
    date_from = request.args.get("from", "")
    date_to = request.args.get("to", "")
    cat_filter = request.args.get("cat", "")
    device_q = request.args.get("device", "").lower()
    release = request.args.get("release", "")
    exec_status = request.args.get("exec", "")
    task_type = request.args.get("tt", "")
    test_status = request.args.get("ts", "")

    filtered = []
    for e in entries:
        iso_date = ""
        raw_date = e.get("sign_off_date", "")
        if raw_date:
            try:
                iso_date = datetime.strptime(raw_date, "%m/%d/%Y").strftime("%Y-%m-%d")
            except Exception:
                iso_date = ""
        if date_from and iso_date < date_from:
            continue
        if date_to and iso_date > date_to:
            continue
        if cat_filter and e.get("category", "") != cat_filter:
            continue
        if device_q and device_q not in e.get("device", "").lower():
            continue
        if release and e.get("release", "") != release:
            continue
        if exec_status and e.get("e2e_execution", "") != exec_status:
            continue
        if task_type and e.get("task_type", "") != task_type:
            continue
        if test_status and e.get("test_status", "") != test_status:
            continue
        filtered.append(e)

    filtered.sort(key=_parse_signoff, reverse=True)

    # Group by category
    grouped = {}
    for cat in CATEGORIES:
        ce = [e for e in filtered if e.get("category") == cat]
        if ce:
            grouped[cat] = ce

    if not grouped:
        return jsonify({"ok": False, "error": "No entries match the selected filters."})

    # Build HTML email body
    tbl_style = 'border-collapse:collapse;font-family:Arial,sans-serif;font-size:12px;width:100%'
    th_style = 'background:#bbdefb;color:#1a237e;padding:8px 10px;text-align:center;font-size:11px;border:1px solid #ccc;white-space:nowrap'
    td_style = 'padding:7px 10px;border:1px solid #ddd;text-align:center;font-size:12px;white-space:nowrap'
    td_left = 'padding:7px 10px;border:1px solid #ddd;text-align:left;font-size:12px;font-weight:600;white-space:nowrap'
    cat_style = 'font-size:14px;font-weight:700;color:#1a237e;margin:18px 0 6px;padding:6px 0;border-bottom:2px solid #1a237e'

    date_range = ""
    if date_from or date_to:
        date_range = f" ({date_from or 'start'} to {date_to or 'present'})"

    html = f'<div style="font-family:Arial,sans-serif;overflow-x:auto"><h3 style="color:#1a237e">DEM Tracker Report{date_range}</h3>'
    for cat, cat_entries in grouped.items():
        conf = ' <span style="background:#c62828;color:#fff;font-size:10px;padding:2px 8px;border-radius:8px">CONFIDENTIAL</span>' if cat in CONFIDENTIAL_CATS else ''
        html += f'<div style="{cat_style}">{cat}{conf}</div>'
        html += f'<table style="{tbl_style}">'
        html += '<tr>'
        for h in ["Device/OS","Task Type","Sign Off Date","Release","E2E Execution","PASS %","Test Status","Bug Status","DSHM","BETA","FNC/FCA","Automation","Comments"]:
            html += f'<th style="{th_style}">{h}</th>'
        html += '</tr>'
        for e in cat_entries:
            rel_link = e.get("release_link", "")
            rel_name = e.get("release", "")
            rel_html = f'<a href="{rel_link}" target="_blank" style="color:#1565c0">{rel_name}</a>' if rel_link and rel_link not in ("", "N/A") else rel_name
            html += '<tr>'
            html += f'<td style="{td_left}">{e.get("device","")}</td>'
            html += f'<td style="{td_style}">{e.get("task_type","")}</td>'
            html += f'<td style="{td_style}">{e.get("sign_off_date","")}</td>'
            html += f'<td style="{td_style}">{rel_html}</td>'
            html += f'<td style="{td_style}">{e.get("e2e_execution","")}</td>'
            html += f'<td style="{td_style}">{e.get("pass_pct","")}</td>'
            html += f'<td style="{td_style}">{e.get("test_status","")}</td>'
            html += f'<td style="{td_left};font-size:11px">{linkify_bugs(e.get("bug_status",""))}</td>'
            html += f'<td style="{td_style}">{e.get("dshm_validation","")}</td>'
            html += f'<td style="{td_style}">{e.get("beta_validation","")}</td>'
            html += f'<td style="{td_style}">{e.get("fnc_fca_validation","")}</td>'
            html += f'<td style="{td_style};font-size:11px">{e.get("automation_result","")}</td>'
            html += f'<td style="{td_left};font-size:11px;min-width:300px">{linkify_bugs(e.get("comments",""))}</td>'
            html += '</tr>'
        html += '</table><br><br>'
    html += '<p style="color:#888;font-size:10px;margin-top:16px">Sent from DEM Tracker</p></div>'

    subject = f"DEM Tracker Report{date_range}"
    preview = f'''<!DOCTYPE html><html><head><meta charset="UTF-8"><title>{subject}</title><style>body{{font-family:Arial,sans-serif;margin:0;padding:0}}.toolbar{{background:#1a237e;color:#fff;padding:14px 24px;display:flex;align-items:center;gap:16px;position:sticky;top:0;z-index:10}}.toolbar h2{{margin:0;font-size:1rem;flex:1}}.toolbar button{{padding:8px 20px;border:none;border-radius:6px;font-size:.9rem;cursor:pointer;font-weight:600}}.btn-copy{{background:#bbdefb;color:#1a237e}}.btn-copy:hover{{background:#90caf9}}.btn-back{{background:rgba(255,255,255,.15);color:#fff}}.btn-back:hover{{background:rgba(255,255,255,.25)}}.report{{padding:20px 24px}}.status{{font-size:.85rem;margin-left:10px}}</style></head><body><div class="toolbar"><h2>{subject}</h2><span>To: mmvarshi@amazon.com</span><button class="btn-copy" onclick="copyReport()">&#128203; Copy Report</button><span class="status" id="status"></span><a href="/" style="color:#fff;text-decoration:none;background:rgba(255,255,255,.15);padding:8px 18px;border-radius:6px;font-size:.85rem">&#8592; Back</a></div><input type="hidden" id="emailSubject" value="{subject}"><div class="report" id="reportContent">{html}</div><script>function copyReport(){{var el=document.getElementById('reportContent');var subj=document.getElementById('emailSubject').value;var blob=new Blob([el.innerHTML],{{type:'text/html'}});var item=new ClipboardItem({{'text/html':blob,'text/plain':new Blob([el.innerText],{{type:'text/plain'}})}});function openMail(){{document.getElementById('status').textContent='Copied! Outlook is opening... paste (Ctrl+V) into the email body.';document.getElementById('status').style.color='#69f0ae';setTimeout(function(){{window.location='mailto:mmvarshi@amazon.com?subject='+encodeURIComponent(subj);}},500);}}navigator.clipboard.write([item]).then(function(){{openMail();}}).catch(function(){{var range=document.createRange();range.selectNodeContents(el);var sel=window.getSelection();sel.removeAllRanges();sel.addRange(range);document.execCommand('copy');sel.removeAllRanges();openMail();}});}}</script></body></html>'''
    return preview


@app.route("/uploads/<filename>")
def uploaded_file(filename):
    return send_from_directory(UPLOAD_FOLDER, filename)


@app.route("/delete_attachment/<int:eid>/<filename>", methods=["POST"])
def delete_attachment(eid, filename):
    data = load_data()
    entry = next((e for e in data["entries"] if e["id"] == eid), None)
    if not entry:
        return "Not found", 404
    files = entry.get("automation_files", [])
    if filename in files:
        files.remove(filename)
        entry["automation_files"] = files
        save_data(data)
    filepath = os.path.join(UPLOAD_FOLDER, filename)
    if os.path.exists(filepath):
        os.remove(filepath)
    from flask import jsonify
    return jsonify({"ok": True})


def seed_if_empty():
    if os.path.exists(DB_FILE):
        return
    entries = [
        {"id":37,"category":"3P FTV","device":"Chaoyang","task_type":"Planned","sign_off_date":"04/24/2026","release":"Chaoyang Day30 SC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":38,"category":"3P FTV","device":"Avanta","task_type":"Planned","sign_off_date":"06/06/2026","release":"Avanta Day1 FIC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":39,"category":"3P FTV","device":"Avanta","task_type":"Planned","sign_off_date":"06/27/2026","release":"Avanta Day1 SC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":5,"category":"SMP/FTVe OTAs - AOSP","device":"R29 AOSP","task_type":"Planned","sign_off_date":"04/14/2026","release":"R29 AOSP LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":6,"category":"SMP/FTVe OTAs - AOSP","device":"R29 AOSP","task_type":"Planned","sign_off_date":"04/28/2026","release":"R29 AOSP GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":7,"category":"SMP/FTVe OTAs - AOSP","device":"R29 AOSP","task_type":"Planned","sign_off_date":"05/12/2026","release":"R29 AOSP GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":8,"category":"SMP/FTVe OTAs - AOSP","device":"R30 AOSP","task_type":"Planned","sign_off_date":"05/19/2026","release":"R30 AOSP LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":9,"category":"SMP/FTVe OTAs - AOSP","device":"R30 AOSP","task_type":"Planned","sign_off_date":"06/09/2026","release":"R30 AOSP GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":10,"category":"SMP/FTVe OTAs - AOSP","device":"R30 AOSP","task_type":"Planned","sign_off_date":"06/23/2026","release":"R30 AOSP GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":91,"category":"SMP/FTVe OTAs - AOSP","device":"R31 AOSP","task_type":"Planned","sign_off_date":"06/30/2026","release":"R31 AOSP LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":92,"category":"SMP/FTVe OTAs - AOSP","device":"R31 AOSP","task_type":"Planned","sign_off_date":"07/21/2026","release":"R31 AOSP GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":93,"category":"SMP/FTVe OTAs - AOSP","device":"R31 AOSP","task_type":"Planned","sign_off_date":"08/04/2026","release":"R31 AOSP GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":94,"category":"SMP/FTVe OTAs - AOSP","device":"R32 AOSP","task_type":"Planned","sign_off_date":"08/11/2026","release":"R32 AOSP LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":95,"category":"SMP/FTVe OTAs - AOSP","device":"R32 AOSP","task_type":"Planned","sign_off_date":"09/01/2026","release":"R32 AOSP GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":96,"category":"SMP/FTVe OTAs - AOSP","device":"R32 AOSP","task_type":"Planned","sign_off_date":"09/15/2026","release":"R32 AOSP GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":97,"category":"SMP/FTVe OTAs - AOSP","device":"R33 AOSP","task_type":"Planned","sign_off_date":"09/22/2026","release":"R33 AOSP LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":98,"category":"SMP/FTVe OTAs - AOSP","device":"R33 AOSP","task_type":"Planned","sign_off_date":"10/13/2026","release":"R33 AOSP GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":99,"category":"SMP/FTVe OTAs - AOSP","device":"R33 AOSP","task_type":"Planned","sign_off_date":"10/27/2026","release":"R33 AOSP GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":100,"category":"SMP/FTVe OTAs - AOSP","device":"R34 AOSP","task_type":"Planned","sign_off_date":"11/03/2026","release":"R34 AOSP LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":101,"category":"SMP/FTVe OTAs - AOSP","device":"R34 AOSP","task_type":"Planned","sign_off_date":"11/24/2026","release":"R34 AOSP GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":102,"category":"SMP/FTVe OTAs - AOSP","device":"R34 AOSP","task_type":"Planned","sign_off_date":"12/15/2026","release":"R34 AOSP GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":103,"category":"SMP/FTVe OTAs - AOSP","device":"R35 AOSP","task_type":"Planned","sign_off_date":"01/19/2027","release":"R35 AOSP LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":104,"category":"SMP/FTVe OTAs - AOSP","device":"R35 AOSP","task_type":"Planned","sign_off_date":"02/09/2027","release":"R35 AOSP GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":105,"category":"SMP/FTVe OTAs - AOSP","device":"R35 AOSP","task_type":"Planned","sign_off_date":"02/23/2027","release":"R35 AOSP GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":48,"category":"SMP/FTVe OTAs - VEGA","device":"R28 VEGA","task_type":"Planned","sign_off_date":"04/17/2026","release":"R28 VEGA LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":49,"category":"SMP/FTVe OTAs - VEGA","device":"R29 VEGA","task_type":"Planned","sign_off_date":"04/14/2026","release":"R29 VEGA LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":50,"category":"SMP/FTVe OTAs - VEGA","device":"R29 VEGA","task_type":"Planned","sign_off_date":"04/28/2026","release":"R29 VEGA GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":51,"category":"SMP/FTVe OTAs - VEGA","device":"R29 VEGA","task_type":"Planned","sign_off_date":"05/12/2026","release":"R29 VEGA GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":52,"category":"SMP/FTVe OTAs - VEGA","device":"R30 VEGA","task_type":"Planned","sign_off_date":"05/19/2026","release":"R30 VEGA LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":53,"category":"SMP/FTVe OTAs - VEGA","device":"R30 VEGA","task_type":"Planned","sign_off_date":"06/09/2026","release":"R30 VEGA GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":54,"category":"SMP/FTVe OTAs - VEGA","device":"R30 VEGA","task_type":"Planned","sign_off_date":"06/23/2026","release":"R30 VEGA GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":55,"category":"SMP/FTVe OTAs - VEGA","device":"R31 VEGA","task_type":"Planned","sign_off_date":"06/30/2026","release":"R31 VEGA LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":56,"category":"SMP/FTVe OTAs - VEGA","device":"R31 VEGA","task_type":"Planned","sign_off_date":"07/21/2026","release":"R31 VEGA GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":57,"category":"SMP/FTVe OTAs - VEGA","device":"R31 VEGA","task_type":"Planned","sign_off_date":"08/04/2026","release":"R31 VEGA GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":58,"category":"SMP/FTVe OTAs - VEGA","device":"R32 VEGA","task_type":"Planned","sign_off_date":"08/11/2026","release":"R32 VEGA LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":59,"category":"SMP/FTVe OTAs - VEGA","device":"R32 VEGA","task_type":"Planned","sign_off_date":"09/01/2026","release":"R32 VEGA GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":60,"category":"SMP/FTVe OTAs - VEGA","device":"R32 VEGA","task_type":"Planned","sign_off_date":"09/15/2026","release":"R32 VEGA GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":61,"category":"SMP/FTVe OTAs - VEGA","device":"R33 VEGA","task_type":"Planned","sign_off_date":"09/22/2026","release":"R33 VEGA LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":62,"category":"SMP/FTVe OTAs - VEGA","device":"R33 VEGA","task_type":"Planned","sign_off_date":"10/13/2026","release":"R33 VEGA GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":63,"category":"SMP/FTVe OTAs - VEGA","device":"R33 VEGA","task_type":"Planned","sign_off_date":"10/27/2026","release":"R33 VEGA GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":64,"category":"SMP/FTVe OTAs - VEGA","device":"R34 VEGA","task_type":"Planned","sign_off_date":"11/03/2026","release":"R34 VEGA LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":65,"category":"SMP/FTVe OTAs - VEGA","device":"R34 VEGA","task_type":"Planned","sign_off_date":"11/24/2026","release":"R34 VEGA GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":66,"category":"SMP/FTVe OTAs - VEGA","device":"R34 VEGA","task_type":"Planned","sign_off_date":"12/15/2026","release":"R34 VEGA GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":67,"category":"SMP/FTVe OTAs - VEGA","device":"R35 VEGA","task_type":"Planned","sign_off_date":"01/19/2027","release":"R35 VEGA LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":68,"category":"SMP/FTVe OTAs - VEGA","device":"R35 VEGA","task_type":"Planned","sign_off_date":"02/09/2027","release":"R35 VEGA GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":69,"category":"SMP/FTVe OTAs - VEGA","device":"R35 VEGA","task_type":"Planned","sign_off_date":"02/23/2027","release":"R35 VEGA GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":70,"category":"SMP/FTVe OTAs - FOS","device":"R29 FOS","task_type":"Planned","sign_off_date":"04/07/2026","release":"R29 FOS LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":71,"category":"SMP/FTVe OTAs - FOS","device":"R29 FOS","task_type":"Planned","sign_off_date":"04/28/2026","release":"R29 FOS GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":72,"category":"SMP/FTVe OTAs - FOS","device":"R29 FOS","task_type":"Planned","sign_off_date":"05/12/2026","release":"R29 FOS GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":73,"category":"SMP/FTVe OTAs - FOS","device":"R30 FOS","task_type":"Planned","sign_off_date":"05/19/2026","release":"R30 FOS LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":74,"category":"SMP/FTVe OTAs - FOS","device":"R30 FOS","task_type":"Planned","sign_off_date":"06/09/2026","release":"R30 FOS GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":75,"category":"SMP/FTVe OTAs - FOS","device":"R30 FOS","task_type":"Planned","sign_off_date":"06/23/2026","release":"R30 FOS GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":76,"category":"SMP/FTVe OTAs - FOS","device":"R31 FOS","task_type":"Planned","sign_off_date":"06/30/2026","release":"R31 FOS LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":77,"category":"SMP/FTVe OTAs - FOS","device":"R31 FOS","task_type":"Planned","sign_off_date":"07/21/2026","release":"R31 FOS GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":78,"category":"SMP/FTVe OTAs - FOS","device":"R31 FOS","task_type":"Planned","sign_off_date":"08/04/2026","release":"R31 FOS GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":79,"category":"SMP/FTVe OTAs - FOS","device":"R32 FOS","task_type":"Planned","sign_off_date":"08/11/2026","release":"R32 FOS LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":80,"category":"SMP/FTVe OTAs - FOS","device":"R32 FOS","task_type":"Planned","sign_off_date":"09/01/2026","release":"R32 FOS GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":81,"category":"SMP/FTVe OTAs - FOS","device":"R32 FOS","task_type":"Planned","sign_off_date":"09/15/2026","release":"R32 FOS GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":82,"category":"SMP/FTVe OTAs - FOS","device":"R33 FOS","task_type":"Planned","sign_off_date":"09/22/2026","release":"R33 FOS LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":83,"category":"SMP/FTVe OTAs - FOS","device":"R33 FOS","task_type":"Planned","sign_off_date":"10/13/2026","release":"R33 FOS GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":84,"category":"SMP/FTVe OTAs - FOS","device":"R33 FOS","task_type":"Planned","sign_off_date":"10/27/2026","release":"R33 FOS GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":85,"category":"SMP/FTVe OTAs - FOS","device":"R34 FOS","task_type":"Planned","sign_off_date":"11/03/2026","release":"R34 FOS LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":86,"category":"SMP/FTVe OTAs - FOS","device":"R34 FOS","task_type":"Planned","sign_off_date":"11/24/2026","release":"R34 FOS GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":87,"category":"SMP/FTVe OTAs - FOS","device":"R34 FOS","task_type":"Planned","sign_off_date":"12/15/2026","release":"R34 FOS GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":88,"category":"SMP/FTVe OTAs - FOS","device":"R35 FOS","task_type":"Planned","sign_off_date":"01/19/2027","release":"R35 FOS LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":89,"category":"SMP/FTVe OTAs - FOS","device":"R35 FOS","task_type":"Planned","sign_off_date":"02/09/2027","release":"R35 FOS GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":90,"category":"SMP/FTVe OTAs - FOS","device":"R35 FOS","task_type":"Planned","sign_off_date":"02/23/2027","release":"R35 FOS GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":11,"category":"AUCC OTAs","device":"EFD 73","task_type":"Planned","sign_off_date":"03/27/2026","release":"EFD 73 LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":12,"category":"AUCC OTAs","device":"EFD 73","task_type":"Planned","sign_off_date":"04/24/2026","release":"EFD 73 GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":13,"category":"AUCC OTAs","device":"EFD 73","task_type":"Planned","sign_off_date":"05/08/2026","release":"EFD 73 GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":14,"category":"AUCC OTAs","device":"EFD 74","task_type":"Planned","sign_off_date":"06/05/2026","release":"EFD 74 LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":15,"category":"AUCC OTAs","device":"EFD 74","task_type":"Planned","sign_off_date":"07/03/2026","release":"EFD 74 GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":16,"category":"AUCC OTAs","device":"EFD 74","task_type":"Planned","sign_off_date":"07/17/2026","release":"EFD 74 GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":17,"category":"AUCC OTAs","device":"EFD 75","task_type":"Planned","sign_off_date":"08/14/2026","release":"EFD 75 LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":18,"category":"AUCC OTAs","device":"EFD 75","task_type":"Planned","sign_off_date":"09/11/2026","release":"EFD 75 GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":19,"category":"AUCC OTAs","device":"EFD 75","task_type":"Planned","sign_off_date":"09/25/2026","release":"EFD 75 GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":40,"category":"1P Device","device":"Capitola","task_type":"Planned","sign_off_date":"03/15/2026","release":"Capitola Factory BD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":41,"category":"1P Device","device":"Capitola","task_type":"Planned","sign_off_date":"03/27/2026","release":"Capitola Factory LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":42,"category":"1P Device","device":"Capitola","task_type":"Planned","sign_off_date":"04/24/2026","release":"Capitola Factory GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":43,"category":"1P Device","device":"Capitola","task_type":"Planned","sign_off_date":"05/08/2026","release":"Capitola Factory GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":20,"category":"1P Device","device":"Brioche","task_type":"Planned","sign_off_date":"02/20/2026","release":"Brioche Factory BD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":21,"category":"1P Device","device":"Brioche","task_type":"Planned","sign_off_date":"04/10/2026","release":"Brioche Factory LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":22,"category":"1P Device","device":"Brioche","task_type":"Planned","sign_off_date":"05/08/2026","release":"Brioche Factory GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":23,"category":"1P Device","device":"Brioche","task_type":"Planned","sign_off_date":"05/15/2026","release":"Brioche Factory GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":24,"category":"1P Device","device":"Seabright/Stinson","task_type":"Planned","sign_off_date":"04/17/2026","release":"Seabright/Stinson Factory BD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":25,"category":"1P Device","device":"Seabright/Stinson","task_type":"Planned","sign_off_date":"06/05/2026","release":"Seabright/Stinson Factory LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":26,"category":"1P Device","device":"Seabright/Stinson","task_type":"Planned","sign_off_date":"07/02/2026","release":"Seabright/Stinson Factory GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":27,"category":"1P Device","device":"Seabright/Stinson","task_type":"Planned","sign_off_date":"07/17/2026","release":"Seabright/Stinson Factory GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":34,"category":"1P Device","device":"Tablet-KH","task_type":"Planned","sign_off_date":"06/25/2026","release":"Kittyhawk Day0 LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":35,"category":"1P Device","device":"Tablet-KH","task_type":"Planned","sign_off_date":"07/16/2026","release":"Kittyhawk Day0 GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":36,"category":"1P Device","device":"Tablet-KH","task_type":"Planned","sign_off_date":"08/13/2026","release":"Kittyhawk Day0 GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":44,"category":"1P Device","device":"Waterton","task_type":"Planned","sign_off_date":"05/04/2026","release":"Waterton Factory BD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":45,"category":"1P Device","device":"Waterton","task_type":"Planned","sign_off_date":"06/05/2026","release":"Waterton Factory LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":46,"category":"1P Device","device":"Waterton","task_type":"Planned","sign_off_date":"07/03/2026","release":"Waterton Factory GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":47,"category":"1P Device","device":"Waterton","task_type":"Planned","sign_off_date":"07/17/2026","release":"Waterton Factory GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":28,"category":"EReader OTAs","device":"SBR APR","task_type":"Planned","sign_off_date":"04/07/2026","release":"SBR APR 26 LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":29,"category":"EReader OTAs","device":"SBR APR","task_type":"Planned","sign_off_date":"04/15/2026","release":"SBR APR 26 GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":30,"category":"EReader OTAs","device":"SBR APR","task_type":"Planned","sign_off_date":"04/29/2026","release":"SBR APR 26 GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":31,"category":"EReader OTAs","device":"SBR JUN","task_type":"Planned","sign_off_date":"05/19/2026","release":"SBR JUN 26 LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":32,"category":"EReader OTAs","device":"SBR JUN","task_type":"Planned","sign_off_date":"05/26/2026","release":"SBR JUN 26 GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":33,"category":"EReader OTAs","device":"SBR JUN","task_type":"Planned","sign_off_date":"06/09/2026","release":"SBR JUN 26 GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":106,"category":"EReader OTAs","device":"SBR JUL","task_type":"Planned","sign_off_date":"06/30/2026","release":"SBR JUL LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":107,"category":"EReader OTAs","device":"SBR JUL","task_type":"Planned","sign_off_date":"07/07/2026","release":"SBR JUL GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":108,"category":"EReader OTAs","device":"SBR JUL","task_type":"Planned","sign_off_date":"07/21/2026","release":"SBR JUL GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":109,"category":"EReader OTAs","device":"SBR SEP","task_type":"Planned","sign_off_date":"08/11/2026","release":"SBR SEP LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":110,"category":"EReader OTAs","device":"SBR SEP","task_type":"Planned","sign_off_date":"08/18/2026","release":"SBR SEP GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":111,"category":"EReader OTAs","device":"SBR SEP","task_type":"Planned","sign_off_date":"09/01/2026","release":"SBR SEP GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":112,"category":"EReader OTAs","device":"SBR OCT","task_type":"Planned","sign_off_date":"09/17/2026","release":"SBR OCT LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":113,"category":"EReader OTAs","device":"SBR OCT","task_type":"Planned","sign_off_date":"09/24/2026","release":"SBR OCT GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":114,"category":"EReader OTAs","device":"SBR OCT","task_type":"Planned","sign_off_date":"10/06/2026","release":"SBR OCT GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":115,"category":"EReader OTAs","device":"SBR NOV","task_type":"Planned","sign_off_date":"10/22/2026","release":"SBR NOV LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":116,"category":"EReader OTAs","device":"SBR NOV","task_type":"Planned","sign_off_date":"10/29/2026","release":"SBR NOV GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":117,"category":"EReader OTAs","device":"SBR NOV","task_type":"Planned","sign_off_date":"11/10/2026","release":"SBR NOV GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":118,"category":"EReader OTAs","device":"SBR DEC","task_type":"Planned","sign_off_date":"11/24/2026","release":"SBR DEC LD","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":119,"category":"EReader OTAs","device":"SBR DEC","task_type":"Planned","sign_off_date":"12/01/2026","release":"SBR DEC GMC","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
        {"id":120,"category":"EReader OTAs","device":"SBR DEC","task_type":"Planned","sign_off_date":"12/10/2026","release":"SBR DEC GM","release_link":"","e2e_execution":"Yet to Start","pass_pct":"N/A","test_status":"Yet to Start","bug_status":"N/A","dshm_validation":"Yet to Start","beta_validation":"Yet to Start","fnc_fca_validation":"Yet to Start","automation_result":"N/A","comments":"Yet to start"},
    ]
    save_data({"entries": entries})
    print(f"Seeded {len(entries)} entries.")


if __name__ == "__main__":
    seed_if_empty()
    port = int(os.environ.get("PORT", 5001))
    if not os.environ.get("RENDER"):
        threading.Timer(1.5, lambda: webbrowser.open(f"http://127.0.0.1:{port}")).start()
    print(f"DEM Tracker running at http://0.0.0.0:{port}")
    app.run(debug=not os.environ.get("RENDER"), port=port, host="0.0.0.0")
