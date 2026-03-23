"""
SpareX Assist - Flask Web Application (Self-Contained)
======================================================
All HTML, CSS, and JS are embedded in this single file.
No templates/ or static/ folders needed.
"""

import os
import re
import math
import traceback
import pandas as pd
from flask import Flask, request, jsonify, Response

app = Flask(__name__)

# ---------------------------------------------------------------------------
# Keyword aliases
# ---------------------------------------------------------------------------
KEYWORD_ALIASES = {
    "motor": ["ret motor"], "ret": ["ret motor"],
    "adapter": ["adapter","power adapter","psu adapter","sma adapter","pa adapter","pwr adapter","interface"],
    "pin": ["pin","pin block","probe"], "probe": ["probe","rf probe","probe hss","probe ascf"],
    "connector": ["connector","rf connector","power connector","trx rf connector"],
    "fuse": ["fuse","smd fuse"], "cable": ["cable","fibre cable","rf cable"],
    "sfp": ["sfp","sfp module"], "card": ["card","fpga card"], "fan": ["fan","cooling fan"],
    "relay": ["relay"], "cover": ["cover"], "plug": ["plug"], "screw": ["screw"],
    "washer": ["washer"], "tape": ["tape"], "switch": ["switch"], "coupler": ["coupler"],
    "splitter": ["splitter","power splitter"], "ic": ["ic"],
    "receptacle": ["recepticle","receptacle","trx receptacle"],
    "attenuator": ["attenuator","sma attenuator"], "bushing": ["bushing"],
    "usb": ["usb hub","usb"], "controller": ["controller"], "shunt": ["shunt"],
    "spring": ["gas spring","spring"], "pad": ["pad","pads"], "unit": ["unit"],
    "block": ["dc block","pin block"],
    "power": ["power adapter","power splitter","power connector","pwr adapter","power supply"],
    "rf": ["rf probe","rf connector","rf cable","rf adapter"],
    "sma": ["sma adapter","sma connector","sma attenuator"], "bearing": ["bearing"],
}

INTENT_PATTERNS = [
    (re.compile(r"^(?:where\s+is|where\s+are|where\s+can\s+i\s+find|location\s+of|find\s+location|kahan\s+hai|kaha\s+hai|locate)\s+(.+)$", re.I), "location"),
    (re.compile(r"^(?:how\s+many|stock\s+of|quantity\s+of|count\s+of|kitne|kitna|available\s+stock|closing\s+stock\s+of|stock\s+check|check\s+stock)\s+(.+)$", re.I), "stock"),
    (re.compile(r"^(?:vendor\s+of|supplier\s+of|who\s+supplies|who\s+is\s+the\s+vendor|manufacturer\s+of|vendor\s+for|supplier\s+for)\s+(.+)$", re.I), "vendor"),
    (re.compile(r"^(?:which\s+project\s+(?:has|uses|for)|project\s+of|project\s+for|kis\s+project)\s+(.+)$", re.I), "project"),
    (re.compile(r"^(?:test\s+bench\s+(?:for|of)|which\s+bench|bench\s+for|used\s+(?:on|in|at)\s+which\s+bench)\s+(.+)$", re.I), "bench"),
    (re.compile(r"^(?:what\s+is\s+in|show\s+(?:all\s+in|items\s+in)|list\s+(?:all\s+in|items\s+in)|parts\s+in)\s+(m\d+)$", re.I), "almira_list"),
    (re.compile(r"^(?:what\s+is\s+in|show\s+(?:all\s+in|items\s+in)|list\s+(?:all\s+in|items\s+in)|parts\s+in)\s+(?:zone\s+)?(00[a-dA-D])$", re.I), "zone_list"),
    (re.compile(r"^(?:show\s+all|list\s+all|all)\s+(.+?)(?:\s+type)?$", re.I), "type_filter"),
    (re.compile(r"^(?:part\s+code\s+(?:of|for)|code\s+(?:of|for)|what\s+is\s+the\s+(?:part\s+)?code\s+(?:of|for))\s+(.+)$", re.I), "partcode"),
    (re.compile(r"^(?:tell\s+me\s+about|details\s+of|info\s+(?:of|about|on)|full\s+info|show\s+details)\s+(.+)$", re.I), "full_info"),
]

# ---------------------------------------------------------------------------
# SpareEngine
# ---------------------------------------------------------------------------
class SpareEngine:
    def __init__(self):
        self.df = None
        self.file_path = None
        self.columns = []

    def load_file(self, path):
        try:
            ext = os.path.splitext(path)[1].lower()
            if ext in (".xlsx", ".xls"):
                self.df = pd.read_excel(path, engine="openpyxl")
            elif ext == ".csv":
                self.df = pd.read_csv(path)
            else:
                return f"Unsupported: {ext}"
            self.df.columns = [str(c).strip() for c in self.df.columns]
            self.columns = list(self.df.columns)
            self.file_path = path
            return f"Loaded {os.path.basename(path)} - {len(self.df)} records."
        except Exception as e:
            return f"Error: {e}"

    def _n(self, t): return re.sub(r"\s+", " ", str(t).lower().strip())
    def _fm(self, q, t): return all(w in self._n(t) for w in self._n(q).split())

    def _s(self, val):
        if val is None: return "\u2014"
        try:
            if isinstance(val, float) and (math.isnan(val) or math.isinf(val)): return "\u2014"
            if pd.isna(val): return "\u2014"
        except (TypeError, ValueError): pass
        s = str(val).strip()
        return s if s else "\u2014"

    def _gc(self, name):
        for c in self.columns:
            if self._n(c) == self._n(name): return c
        return name

    def _find(self, term, mx=20):
        if self.df is None: return []
        sl = self._n(term); res = []; seen = set()
        exp = [term]
        for ak, av in KEYWORD_ALIASES.items():
            if sl == ak or sl in [self._n(v) for v in av]:
                for a in av:
                    if self._n(a) != sl: exp.append(a)
                if ak != sl: exp.append(ak)
        dc, cc = self._gc("DESCRIPTION"), self._gc("PART CODE")
        for i, r in self.df.iterrows():
            if i in seen: continue
            c = self._n(str(r.get(dc,""))) + " " + self._n(str(r.get(cc,"")))
            for t in exp:
                if self._fm(t, c): res.append(r.to_dict()); seen.add(i); break
            if len(res) >= mx: break
        if not res:
            for i, r in self.df.iterrows():
                if i in seen: continue
                c = " ".join(str(v) for v in r.values)
                for t in exp:
                    if self._fm(t, c): res.append(r.to_dict()); seen.add(i); break
                if len(res) >= mx: break
        return res

    def _di(self, q):
        for p, intent in INTENT_PATTERNS:
            m = p.match(q.strip())
            if m: return intent, m.group(1).strip()
        return None, q

    def _cc(self, d):
        return {str(k): self._s(v) for k, v in d.items() if not str(k).startswith("Unnamed")}

    def smart_query(self, query):
        if self.df is None: return {"answer": "Data file not loaded!", "cards": []}
        intent, st = self._di(query)
        if intent == "almira_list": return self._a_almira(st)
        if intent == "zone_list": return self._a_zone(st)
        if intent == "type_filter": return self._a_type(st)
        parts = self._find(st)
        if not parts: return {"answer": f'No results found for "{st}". Try different keywords.', "cards": []}
        if intent == "location": return self._a_loc(st, parts)
        if intent == "stock": return self._a_stock(st, parts)
        if intent == "vendor": return self._a_vendor(st, parts)
        if intent == "project": return self._a_proj(st, parts)
        if intent == "bench": return self._a_bench(st, parts)
        if intent == "partcode": return self._a_code(st, parts)
        if intent == "full_info": return self._a_full(st, parts)
        return self._a_gen(st, parts)

    def _a_loc(self, t, parts):
        lines = []
        for p in parts[:5]:
            d=self._s(p.get(self._gc("DESCRIPTION"))); a=self._s(p.get(self._gc("ALMIRA NO")))
            z=self._s(p.get(self._gc("ZONE"))); b=self._s(p.get(self._gc("BIN"))); l=self._s(p.get(self._gc("LOCATION")))
            lines.append(f'<strong>{d}</strong> is located at:\n   Almira: <strong>{a}</strong> | Zone: <strong>{z}</strong> | Bin: <strong>{b}</strong>\n   Location Code: <strong>{l}</strong>')
        ans = f'Location for "{t}":\n\n' + "\n\n".join(lines)
        if len(parts) > 5: ans += f"\n\n... and {len(parts)-5} more."
        return {"answer": ans, "cards": []}

    def _a_stock(self, t, parts):
        lines = []
        for p in parts[:5]:
            d=self._s(p.get(self._gc("DESCRIPTION"))); o=self._s(p.get(self._gc("OPENING STOCK")))
            i=self._s(p.get(self._gc("ISSUED"))); r=self._s(p.get(self._gc("RECD.")))
            c=self._s(p.get(self._gc("CLOSING STOCK")))
            lines.append(f'<strong>{d}</strong>:\n   Opening: {o} | Issued: {i} | Received: {r} | Closing: <strong>{c}</strong>')
        ans = f'Stock info for "{t}":\n\n' + "\n\n".join(lines)
        if len(parts) > 5: ans += f"\n\n... and {len(parts)-5} more."
        return {"answer": ans, "cards": []}

    def _a_vendor(self, t, parts):
        lines = []
        for p in parts[:5]:
            d=self._s(p.get(self._gc("DESCRIPTION"))); v=self._s(p.get(self._gc("VENDOR")))
            a=self._s(p.get(self._gc("VENDOR ADDRESS")))
            lines.append(f'<strong>{d}</strong>:\n   Vendor: <strong>{v}</strong> ({a})')
        ans = f'Vendor info for "{t}":\n\n' + "\n\n".join(lines)
        if len(parts) > 5: ans += f"\n\n... and {len(parts)-5} more."
        return {"answer": ans, "cards": []}

    def _a_proj(self, t, parts):
        projects = set(); dn = "\u2014"
        for p in parts:
            pr = self._s(p.get(self._gc("PROJECT")))
            if pr != "\u2014": projects.add(pr)
            d = self._s(p.get(self._gc("DESCRIPTION")))
            if d != "\u2014": dn = d
        if projects:
            return {"answer": f'<strong>{dn}</strong> is found in project(s):\n\n   {", ".join(sorted(projects))}', "cards": []}
        return {"answer": f'No project info found for "{t}".', "cards": []}

    def _a_bench(self, t, parts):
        benches = set(); dn = "\u2014"
        for p in parts:
            b = self._s(p.get(self._gc("TEST BENCH")))
            if b != "\u2014": benches.add(b)
            d = self._s(p.get(self._gc("DESCRIPTION")))
            if d != "\u2014": dn = d
        if benches:
            return {"answer": f'<strong>{dn}</strong> is used on:\n\n   {", ".join(sorted(benches))}', "cards": []}
        return {"answer": f'No test bench info found for "{t}".', "cards": []}

    def _a_code(self, t, parts):
        lines = [f'<strong>{self._s(p.get(self._gc("DESCRIPTION")))}</strong> -> Part Code: <strong>{self._s(p.get(self._gc("PART CODE")))}</strong>' for p in parts[:5]]
        return {"answer": f'Part code for "{t}":\n\n' + "\n".join(lines), "cards": []}

    def _a_full(self, t, parts):
        return {"answer": f'Found <strong>{len(parts)}</strong> result(s) for "{t}":', "cards": [self._cc(p) for p in parts[:5]]}

    def _a_almira(self, code):
        if self.df is None: return {"answer": "Data file not loaded!", "cards": []}
        col = self._gc("ALMIRA NO"); cu = code.upper()
        m = self.df[self.df[col].astype(str).str.strip().str.upper() == cu]
        if m.empty: return {"answer": f'No items in Almira <strong>{cu}</strong>.', "cards": []}
        lines = [f"  {self._s(r.get(self._gc('DESCRIPTION')))}  (Zone: {self._s(r.get(self._gc('ZONE')))}, {self._s(r.get(self._gc('BIN')))})" for _, r in m.head(15).iterrows()]
        ans = f'Items in Almira <strong>{cu}</strong> ({len(m)} total):\n\n' + "\n".join(lines)
        if len(m) > 15: ans += f"\n\n... and {len(m)-15} more."
        return {"answer": ans, "cards": []}

    def _a_zone(self, code):
        if self.df is None: return {"answer": "Data file not loaded!", "cards": []}
        col = self._gc("ZONE"); cu = code.upper()
        m = self.df[self.df[col].astype(str).str.strip().str.upper() == cu]
        if m.empty: return {"answer": f'No items in Zone <strong>{cu}</strong>.', "cards": []}
        lines = [f"  {self._s(r.get(self._gc('DESCRIPTION')))}  (Almira: {self._s(r.get(self._gc('ALMIRA NO')))}, {self._s(r.get(self._gc('BIN')))})" for _, r in m.head(15).iterrows()]
        ans = f'Items in Zone <strong>{cu}</strong> ({len(m)} total):\n\n' + "\n".join(lines)
        if len(m) > 15: ans += f"\n\n... and {len(m)-15} more."
        return {"answer": ans, "cards": []}

    def _a_type(self, tt):
        if self.df is None: return {"answer": "Data file not loaded!", "cards": []}
        col = self._gc("TYPE"); tl = self._n(tt)
        m = self.df[self.df[col].astype(str).apply(self._n) == tl]
        if m.empty: m = self.df[self.df[col].astype(str).apply(lambda x: self._fm(tt, x))]
        if m.empty: return {"answer": f'No items with type "{tt}".', "cards": []}
        lines = [f"  {self._s(r.get(self._gc('DESCRIPTION')))}  (Location: {self._s(r.get(self._gc('LOCATION')))})" for _, r in m.head(15).iterrows()]
        ans = f'All <strong>{tt.upper()}</strong> type ({len(m)} total):\n\n' + "\n".join(lines)
        if len(m) > 15: ans += f"\n\n... and {len(m)-15} more."
        return {"answer": ans, "cards": []}

    def _a_gen(self, t, parts):
        f = parts[0]
        d=self._s(f.get(self._gc("DESCRIPTION"))); a=self._s(f.get(self._gc("ALMIRA NO")))
        z=self._s(f.get(self._gc("ZONE"))); b=self._s(f.get(self._gc("BIN")))
        l=self._s(f.get(self._gc("LOCATION"))); cs=self._s(f.get(self._gc("CLOSING STOCK")))
        pj=self._s(f.get(self._gc("PROJECT"))); v=self._s(f.get(self._gc("VENDOR")))
        pc=self._s(f.get(self._gc("PART CODE"))); tb=self._s(f.get(self._gc("TEST BENCH")))
        ans = (f'Found <strong>{len(parts)}</strong> result(s) for "{t}":\n\n'
               f'<strong>{d}</strong>\n   Location: Almira <strong>{a}</strong> | Zone <strong>{z}</strong> | <strong>{b}</strong>\n'
               f'   Location Code: <strong>{l}</strong>\n   Closing Stock: <strong>{cs}</strong>\n'
               f'   Project: {pj}\n   Part Code: {pc}\n   Vendor: {v}')
        if tb != "\u2014": ans += f"\n   Test Bench: {tb}"
        cards = [self._cc(p) for p in parts[1:6]] if len(parts) > 1 else []
        if len(parts) > 1: ans += "\n\n-- More results --"
        return {"answer": ans, "cards": cards}

    def get_stats(self):
        if self.df is None: return "No file loaded."
        return f"File: {os.path.basename(self.file_path)}\nTotal Records: {len(self.df)}\nColumns ({len(self.columns)}): {', '.join(self.columns)}"


# ---------------------------------------------------------------------------
# Load data
# ---------------------------------------------------------------------------
engine = SpareEngine()
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_FILE = "spares_data.csv"
data_path = os.path.join(BASE_DIR, DATA_FILE)

try:
    if os.path.exists(data_path):
        print(engine.load_file(data_path))
    else:
        print(f"Data file not found: {data_path}")
        print(f"Files in dir: {os.listdir(BASE_DIR)}")
except Exception as e:
    print(f"Startup error: {e}")
    traceback.print_exc()


# ---------------------------------------------------------------------------
# Embedded HTML (complete page with inline CSS + JS)
# ---------------------------------------------------------------------------
HTML_PAGE = """<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta name="description" content="SpareX Assist - AI Chat Assistant for finding spare parts">
<title>SpareX Assist - AI Spare Finder</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap" rel="stylesheet">
<style>
*,*::before,*::after{box-sizing:border-box;margin:0;padding:0}
:root{--bg-dark:#0d1117;--bg-panel:#161b22;--bg-card:#1c2333;--bg-input:#0d1117;--bg-ub:#0f3460;--bg-bb:#1b4332;--fg:#e6edf3;--fg-m:#8b949e;--fg-a:#00d2ff;--fg-ag:rgba(0,210,255,.15);--fg-um:#fff;--fg-bm:#c8f7c5;--fg-h:#ffd93d;--fg-e:#ff6b6b;--btn:#00bcd4;--btn-h:#00e5ff;--r:12px;--rs:8px;--t:.2s ease}
html{height:100%}
body{font-family:'Inter','Segoe UI',system-ui,sans-serif;background:var(--bg-dark);color:var(--fg);height:100vh;display:flex;flex-direction:column;overflow:hidden}
#top-bar{background:var(--bg-panel);border-bottom:1px solid rgba(255,255,255,.06);padding:14px 24px;display:flex;align-items:center;justify-content:space-between;flex-shrink:0}
.tl{display:flex;align-items:center;gap:10px}
.logo{font-size:28px;filter:drop-shadow(0 0 8px rgba(0,210,255,.4))}
.title{font-size:20px;font-weight:700;background:linear-gradient(135deg,var(--fg-a),#7c3aed);-webkit-background-clip:text;-webkit-text-fill-color:transparent;background-clip:text}
.sub{font-size:12px;color:var(--fg-m);margin-top:2px}
.pill{font-size:11px;font-weight:600;padding:5px 14px;border-radius:20px;letter-spacing:.3px}
.pill.on{background:rgba(46,160,67,.15);color:#3fb950;border:1px solid rgba(46,160,67,.3)}
.pill.off{background:rgba(255,107,107,.15);color:var(--fg-e);border:1px solid rgba(255,107,107,.3)}
#chat-area{flex:1;overflow-y:auto;padding:20px 0;scroll-behavior:smooth}
#chat-area::-webkit-scrollbar{width:6px}
#chat-area::-webkit-scrollbar-track{background:transparent}
#chat-area::-webkit-scrollbar-thumb{background:rgba(255,255,255,.12);border-radius:3px}
#msgs{max-width:820px;margin:0 auto;padding:0 20px}
.msg{margin-bottom:16px}
.um{display:flex;flex-direction:column;align-items:flex-end}
.bm{display:flex;flex-direction:column;align-items:flex-start}
.ml{font-size:11px;font-weight:600;margin-bottom:4px;padding:0 4px}
.um .ml{color:var(--fg-m)} .bm .ml{color:var(--fg-a)}
.mb{padding:14px 18px;border-radius:var(--r);max-width:85%;line-height:1.6;font-size:14px;white-space:pre-wrap;word-wrap:break-word;box-shadow:0 2px 8px rgba(0,0,0,.2)}
.ub{background:var(--bg-ub);color:var(--fg-um);border-bottom-right-radius:4px;border:1px solid rgba(15,52,96,.5)}
.bb{background:var(--bg-bb);color:var(--fg-bm);border-bottom-left-radius:4px;border:1px solid rgba(27,67,50,.5)}
.bb strong{color:#fff;font-weight:600}
.bb code{background:rgba(0,0,0,.3);padding:2px 7px;border-radius:4px;font-family:'SF Mono','Fira Code',monospace;font-size:13px;color:var(--fg-a)}
.rc{background:var(--bg-card);border:1px solid rgba(255,255,255,.06);border-radius:var(--rs);padding:14px 18px;margin:8px 0 8px 40px;max-width:700px;box-shadow:0 2px 12px rgba(0,0,0,.25);transition:border-color var(--t),transform var(--t)}
.rc:hover{border-color:rgba(0,210,255,.2);transform:translateY(-1px)}
.cr{display:flex;padding:3px 0;font-size:13px;gap:8px}
.ck{font-weight:600;color:var(--fg-h);min-width:140px;flex-shrink:0}
.cv{color:var(--fg);word-break:break-word}
#input-bar{background:var(--bg-panel);border-top:1px solid rgba(255,255,255,.06);padding:16px 24px 12px;flex-shrink:0}
.iw{max-width:820px;margin:0 auto;display:flex;gap:10px;align-items:center}
#ui{flex:1;background:var(--bg-input);border:1px solid rgba(255,255,255,.1);border-radius:var(--r);padding:14px 18px;font-family:inherit;font-size:14px;color:var(--fg);outline:none;transition:border-color var(--t),box-shadow var(--t)}
#ui::placeholder{color:var(--fg-m)}
#ui:focus{border-color:var(--fg-a);box-shadow:0 0 0 3px var(--fg-ag)}
#sb{width:48px;height:48px;border-radius:50%;border:none;background:linear-gradient(135deg,var(--btn),#7c3aed);color:#fff;cursor:pointer;display:flex;align-items:center;justify-content:center;flex-shrink:0;transition:transform var(--t),box-shadow var(--t),opacity var(--t);box-shadow:0 2px 12px rgba(0,188,212,.3)}
#sb:hover{transform:scale(1.08);box-shadow:0 4px 20px rgba(0,188,212,.5)}
#sb:active{transform:scale(.95)}
#sb:disabled{opacity:.5;cursor:not-allowed;transform:none}
.ih{max-width:820px;margin:8px auto 0;font-size:11px;color:var(--fg-m);text-align:center}
.ih kbd{background:rgba(255,255,255,.08);padding:1px 6px;border-radius:4px;font-family:inherit;font-size:10px;border:1px solid rgba(255,255,255,.12)}
.ti{display:flex;align-items:center;gap:4px;padding:14px 18px}
.td{width:8px;height:8px;border-radius:50%;background:var(--fg-a);animation:tb 1.4s infinite ease-in-out both}
.td:nth-child(1){animation-delay:0s}.td:nth-child(2){animation-delay:.16s}.td:nth-child(3){animation-delay:.32s}
@keyframes tb{0%,80%,100%{transform:scale(0);opacity:.4}40%{transform:scale(1);opacity:1}}
.ai{animation:su .35s cubic-bezier(.16,1,.3,1)}
@keyframes su{from{opacity:0;transform:translateY(12px)}to{opacity:1;transform:translateY(0)}}
@media(max-width:640px){#top-bar{padding:10px 14px}.sub{display:none}.title{font-size:17px}#msgs{padding:0 12px}.mb{max-width:92%;font-size:13px}.rc{margin-left:12px;margin-right:12px}#input-bar{padding:12px 14px 8px}#ui{padding:12px 14px;font-size:14px}}
</style>
</head>
<body>
<header id="top-bar">
  <div class="tl">
    <span class="logo">&#128295;</span>
    <h1 class="title">SpareX Assist</h1>
    <span class="sub">AI Chat Assistant for Spare Finder</span>
  </div>
  <div>
    <span class="pill PILL_CLASS">PILL_TEXT</span>
  </div>
</header>
<main id="chat-area">
  <div id="msgs">
    <div class="msg bm ai">
      <div class="ml">&#129302; SpareX</div>
      <div class="mb bb">&#128075; Welcome to <strong>SpareX Assist!</strong><br><br>I'm your AI assistant for finding spare parts.<br>Just ask me anything! Examples:<br><br>&#128205; <code>where is RET MOTOR</code><br>&#128202; <code>how many RF PROBE</code><br>&#127981; <code>vendor of PROBE HSS</code><br>&#127959;&#65039; <code>which project has PIN</code><br>&#129514; <code>test bench for RF PROBE</code><br>&#128452;&#65039; <code>what is in M03</code><br>&#128203; <code>show all ADAPTER</code><br>&#128269; Or just type any keyword like <code>motor</code><br><br>&#128161; Type <code>help</code> for all commands</div>
    </div>
  </div>
</main>
<footer id="input-bar">
  <div class="iw">
    <input type="text" id="ui" placeholder="Ask about any spare part..." autocomplete="off" autofocus>
    <button id="sb" onclick="send()" title="Send">
      <svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round" stroke-linejoin="round"><line x1="22" y1="2" x2="11" y2="13"/><polygon points="22 2 15 22 11 13 2 9 22 2"/></svg>
    </button>
  </div>
  <div class="ih">Press <kbd>Enter</kbd> to send &middot; Type <kbd>help</kbd> for commands</div>
</footer>
<script>
const M=document.getElementById("msgs"),C=document.getElementById("chat-area"),I=document.getElementById("ui"),B=document.getElementById("sb");
I.addEventListener("keydown",e=>{if(e.key==="Enter"&&!e.shiftKey){e.preventDefault();send()}});
async function send(){const q=I.value.trim();if(!q)return;I.value="";B.disabled=true;addMsg(q,"u");const t=typing();try{const r=await fetch("/api/chat",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({query:q})});const d=await r.json();t.remove();addMsg(d.answer,"b");if(d.cards&&d.cards.length>0)d.cards.forEach(c=>addCard(c))}catch(e){t.remove();addMsg("Connection error. Check if server is running.","b")}finally{B.disabled=false;I.focus()}}
function addMsg(t,s){const w=document.createElement("div");w.className="msg "+(s==="u"?"um":"bm")+" ai";const l=document.createElement("div");l.className="ml";l.textContent=s==="u"?"You":"\\u{1F916} SpareX";const b=document.createElement("div");b.className="mb "+(s==="u"?"ub":"bb");b.innerHTML=t.replace(/\\n/g,"<br>");w.appendChild(l);w.appendChild(b);M.appendChild(w);sb()}
function addCard(d){const c=document.createElement("div");c.className="rc ai";for(const[k,v]of Object.entries(d)){const r=document.createElement("div");r.className="cr";const ke=document.createElement("span");ke.className="ck";ke.textContent=k+":";const ve=document.createElement("span");ve.className="cv";ve.textContent=v;r.appendChild(ke);r.appendChild(ve);c.appendChild(r)}M.appendChild(c);sb()}
function typing(){const w=document.createElement("div");w.className="msg bm ai";const l=document.createElement("div");l.className="ml";l.textContent="\\u{1F916} SpareX";const b=document.createElement("div");b.className="mb bb ti";b.innerHTML='<span class="td"></span><span class="td"></span><span class="td"></span>';w.appendChild(l);w.appendChild(b);M.appendChild(w);sb();return w}
function sb(){requestAnimationFrame(()=>{C.scrollTop=C.scrollHeight})}
</script>
</body>
</html>"""


# ---------------------------------------------------------------------------
# Routes
# ---------------------------------------------------------------------------
@app.errorhandler(500)
def handle_500(e):
    return jsonify({"error": str(e)}), 500


@app.route("/")
def index():
    try:
        loaded = engine.df is not None
        rc = len(engine.df) if loaded else 0
        pill_class = "on" if loaded else "off"
        pill_text = f"● {rc} records loaded" if loaded else "● Data not loaded"
        html = HTML_PAGE.replace("PILL_CLASS", pill_class).replace("PILL_TEXT", pill_text)
        return Response(html, mimetype="text/html")
    except Exception as e:
        return f"<h1>Error</h1><pre>{traceback.format_exc()}</pre>", 500


@app.route("/api/chat", methods=["POST"])
def chat():
    try:
        data = request.get_json(silent=True) or {}
        query = data.get("query", "").strip()
        if not query:
            return jsonify({"answer": "Please enter a query.", "cards": []})
        q_lower = query.lower()
        if q_lower in ("help", "commands", "?"):
            return jsonify({"answer": _help(), "cards": []})
        if q_lower in ("stats", "info", "status"):
            return jsonify({"answer": engine.get_stats(), "cards": []})
        return jsonify(engine.smart_query(query))
    except Exception as e:
        return jsonify({"answer": f"Server error: {e}", "cards": []})


@app.route("/debug")
def debug_info():
    return jsonify({
        "base_dir": BASE_DIR,
        "data_exists": os.path.exists(data_path),
        "loaded": engine.df is not None,
        "records": len(engine.df) if engine.df is not None else 0,
        "files": os.listdir(BASE_DIR),
    })


def _help():
    return (
        '<strong>SpareX Assist - Commands:</strong>\n\n'
        '<strong>Location:</strong>\n   "where is RET MOTOR"\n   "find location motor"\n\n'
        '<strong>Stock Check:</strong>\n   "how many RF PROBE"\n   "stock of PIN"\n\n'
        '<strong>Vendor Info:</strong>\n   "vendor of PROBE HSS"\n   "who supplies RET MOTOR"\n\n'
        '<strong>Project Info:</strong>\n   "which project has PIN"\n\n'
        '<strong>Test Bench:</strong>\n   "test bench for RF PROBE"\n\n'
        '<strong>Almira Listing:</strong>\n   "what is in M03"\n\n'
        '<strong>Type Filter:</strong>\n   "show all ADAPTER"\n   "all PIN"\n\n'
        '<strong>General Search:</strong>\n   Just type any keyword: motor, bearing, 12345\n\n'
        '<strong>Other Commands:</strong>\n   stats  - Show file info\n   help   - Show this help'
    )


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(host="0.0.0.0", port=port, debug=True)
