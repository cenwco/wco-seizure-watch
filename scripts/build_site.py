import json, pathlib
import sys
SRC=sys.argv[1] if len(sys.argv)>1 else 'data/processed/events_latest.json'
OUT=sys.argv[2] if len(sys.argv)>2 else 'site/index.html'
import json as _json
TR = _json.load(open(str(pathlib.Path(__file__).resolve().parents[1]/'site'/'data'/'translations.json')))
_rows = _json.loads(pathlib.Path(SRC).read_text())
for _r in _rows:                      # valeurs Seizure Watch ramenées aux clés CEN / noms du glossaire
    if _r.get('co') in TR['map']: _r['co'] = TR['map'][_r['co']]
    if _r.get('c') in TR['map']: _r['c'] = TR['map'][_r['c']]
    for _k in ('o','de'):
        if _r.get(_k) in TR['map']: _r[_k] = TR['map'][_r[_k]]
data = _json.dumps(_rows, ensure_ascii=False, separators=(',',':'))
import yaml as _yaml
_news_path = pathlib.Path(sys.argv[3]) if len(sys.argv) > 3 else pathlib.Path(SRC).parent / 'news_latest.json'
_news = _json.loads(_news_path.read_text()) if _news_path.exists() else []
_cur_path = pathlib.Path(sys.argv[4]) if len(sys.argv) > 4 else pathlib.Path(__file__).resolve().parents[1] / 'sources' / 'curated.yaml'
_cur = _yaml.safe_load(open(_cur_path)).get('items', []) if _cur_path.exists() else []
news_json = _json.dumps({'news': _news, 'curated': [{k: (v.isoformat() if hasattr(v, 'isoformat') else v) for k, v in c.items()} for c in _cur]}, ensure_ascii=False, separators=(',',':'))
# Registre des sources (page « Sources ») : fichiers Excel du dossier sources/, lus avec openpyxl
import openpyxl as _ox
_sdir = pathlib.Path(__file__).resolve().parents[1] / 'sources'
def _sheet(name):
    f = _sdir / name
    if not f.exists(): return []
    ws = _ox.load_workbook(f, read_only=True, data_only=True).active
    rows = list(ws.iter_rows(values_only=True)); head = [str(h) for h in rows[0]]
    return [dict(zip(head, r)) for r in rows[1:] if any(v is not None for v in r)]
def _s(v): return '' if v is None or (isinstance(v, float) and v != v) else (v.isoformat()[:10] if hasattr(v, 'isoformat') else str(v))
# Compteurs calculés sur nos propres cas : par organisation du registre (nom ou domaine) et par média
import collections as _co, urllib.parse as _up
_by_src = _co.Counter(); _last = {}; _ctry = _co.defaultdict(_co.Counter); _lang = _co.defaultdict(_co.Counter); _by_dom = _co.Counter()
for _r in _rows:
    _k = (_r.get('src') or '').strip().lower()
    _d = _up.urlparse(_r.get('url') or '').netloc.lower().replace('www.', '')
    _by_src[_k] += 1; _by_dom[_d] += 1
    if _r.get('d') and _r['d'] > _last.get(_k, ''): _last[_k] = _r['d']
    if _r.get('c'): _ctry[_k][_r['c']] += 1
    if _r.get('lang'): _lang[_k][_r['lang']] += 1
_reg = _sheet('Source_Registry_v2.xlsx')
_off = [[_s(r.get('Organization')) or _s(r.get('Domain')), _s(r.get('Country')), _s(r.get('Org type')), _s(r.get('Source category')), _s(r.get('Domain')), _s(r.get('Press url')), _s(r.get('Language')), _s(r.get('Collection method')),
         _by_src.get(_s(r.get('Organization')).lower(), 0) + _by_dom.get(_s(r.get('Domain')).lower(), 0)] for r in _reg if _s(r.get('Status')) != 'inactive']
_regnames = {_s(r.get('Organization')).lower() for r in _reg}
_med = sorted([[k, _lang[k].most_common(1)[0][0] if _lang[k] else '', _ctry[k].most_common(1)[0][0] if _ctry[k] else '', n, _last.get(k, '')]
               for k, n in _by_src.items() if n >= 10 and k and k not in _regnames], key=lambda x: -x[3])
_med = [[next((_r.get('src') for _r in _rows if (_r.get('src') or '').strip().lower() == m[0]), m[0])] + m[1:] for m in _med]
_qry = [[_s(r.get('Lang')), _s(r.get('Query')), _s(r.get('Channel'))] for r in _sheet('DimSeizureQueries.xlsx')] + [[_s(r.get('Lang')), _s(r.get('Query')), 'google_news (e-commerce)'] for r in _sheet('DimNewsQueries.xlsx')]
_edi = [[_s(r.get('Lang')), _s(r.get('Gl')), _s(r.get('Ceid'))] for r in _sheet('DimGoogleEditions.xlsx')]
src_json = _json.dumps({'off': _off, 'med': _med, 'qry': _qry, 'edi': _edi}, ensure_ascii=False, separators=(',',':'))
lbl_json = _json.dumps({"lbl": TR["lbl"], "sig": TR.get("sig", {})}, ensure_ascii=False, separators=(',',':'))
html = r'''<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Seizure Watch</title>
<style>
:root{color-scheme:light;--bg:#EEF2F7;--panel:#FFFFFF;--edge:#D9E1EC;--ink:#2A2733;--muted:#5F6B7A;--blue:#0064b1;--navy:#004b86;--sky:#00aeef;--tint:#EEF4FB;--tint2:#E5F1F8;--warn:#8a2b2b;--amber:#FBF1D8;--green:#EAF3E2;--now:#E8862B;--font:-apple-system,"Segoe UI",system-ui,Roboto,sans-serif}
@media (prefers-color-scheme:dark){:root:not([data-theme="light"]){--bg:#0F1722;--panel:#162233;--edge:#243448;--ink:#E8EEF5;--muted:#9AA9BC;--tint:#1B2A3F;--tint2:#1B2A3F;--amber:#3A2F14;--green:#1F3320}}
:root[data-theme="dark"]{--bg:#0F1722;--panel:#162233;--edge:#243448;--ink:#E8EEF5;--muted:#9AA9BC;--tint:#1B2A3F;--tint2:#1B2A3F;--amber:#3A2F14;--green:#1F3320}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--ink);font-family:var(--font);font-size:14px}
.top{background:var(--panel);color:var(--ink);border-bottom:1px solid var(--edge);padding:12px 16px;display:flex;align-items:center;justify-content:space-between;gap:12px;flex-wrap:wrap}.top .t{color:var(--navy)}
.top .t{font-size:1.25rem;font-weight:700}.top .s{font-size:.78rem;color:var(--muted)}
.search{display:flex;flex:1 1 320px;max-width:560px;gap:0;border:1px solid var(--edge);border-radius:8px;overflow:hidden;background:var(--panel)}.search input{border:0;border-radius:0;flex:1;padding:8px 10px}.search button{border:0;background:transparent;color:var(--muted);font-size:1.1rem;padding:0 10px;cursor:pointer}
.badge{font-size:.72rem;font-weight:700;background:var(--amber);color:#7a4b00;border-radius:12px;padding:3px 9px}
.lang{display:flex;gap:4px}.lang button{font:600 .85rem var(--font);border:1px solid rgba(255,255,255,.5);background:transparent;color:#fff;border-radius:6px;padding:5px 10px;cursor:pointer}.lang button[aria-pressed="true"]{background:#fff;color:var(--navy)}
.wrap{display:grid;grid-template-columns:200px minmax(0,1fr);gap:14px;padding:14px 16px;max-width:1440px;margin:0 auto}
.nav{display:flex;flex-direction:column;gap:8px;align-self:start;position:sticky;top:14px;min-height:calc(100vh - 28px);background:var(--blue);border-radius:12px;padding:10px}
.nav .note{margin-top:auto}
.brand{background:#fff;border-radius:10px;padding:12px 10px 10px;display:grid;gap:8px;text-align:center}.brand .logo{width:100%;height:auto;display:block}.brand .ttl{font-size:1.1rem;font-weight:700;color:var(--navy)}
.lang{display:flex;border:1px solid rgba(255,255,255,.7);border-radius:8px;overflow:hidden}.lang button{flex:1;font:700 .9rem var(--font);letter-spacing:.06em;border:0;background:transparent;color:#fff;padding:9px 0;cursor:pointer}.lang button[aria-pressed="true"]{background:#fff;color:var(--navy)}
.nav>button{font:500 .92rem var(--font);text-align:left;color:#fff;background:rgba(255,255,255,.12);border:1px solid rgba(255,255,255,.18);border-radius:8px;padding:12px 12px;cursor:pointer}
.nav>button[aria-current="page"]{background:rgba(255,255,255,.3);font-weight:700}
.nav .note{font-size:.7rem;color:#EAF1F9;line-height:1.45;padding:6px 2px}
.main{display:grid;gap:12px;min-width:0}
.page{display:grid;gap:12px;grid-template-columns:repeat(12,minmax(0,1fr))}.page[hidden]{display:none}
.tile{background:var(--panel);border:1px solid var(--edge);border-radius:12px;padding:12px 14px;min-width:0;display:flex;flex-direction:column;gap:8px}
.tile h3{margin:0;font-size:1rem;color:var(--navy)}.tile .sub{font-size:.76rem;color:var(--muted);margin-top:-4px}
.s3{grid-column:span 3}.s4{grid-column:span 4}.s6{grid-column:span 6}.s8{grid-column:span 8}.s12{grid-column:span 12}
.kpi{align-items:center;justify-content:center;background:var(--tint)}.kpi .v{font-size:2rem;font-weight:700;color:var(--navy);font-variant-numeric:tabular-nums}.kpi .k{font-size:.85rem;color:var(--muted);text-align:center}
.filters{flex-direction:row;flex-wrap:wrap;gap:8px;align-items:end}.filters label{display:grid;gap:3px;font-size:.74rem;font-weight:600;color:var(--muted);flex:1 1 150px}
select,input{font:400 .88rem var(--font);color:var(--ink);background:var(--panel);border:1px solid var(--edge);border-radius:6px;padding:7px 8px;width:100%}
.bars{display:grid;gap:5px;max-height:320px;overflow:auto}.bar{display:grid;grid-template-columns:minmax(0,38%) 1fr;gap:8px;align-items:center;font-size:.8rem}
.bar .l{text-align:right;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.bar .t{display:flex;align-items:center;gap:6px}.bar .b{height:14px;background:var(--blue);border-radius:0 3px 3px 0}.bar .n{font-size:.74rem;color:var(--muted);font-variant-numeric:tabular-nums}
.e .b{background:var(--now)}
.cols{display:flex;align-items:flex-end;gap:2px;height:160px;border-bottom:1px solid var(--edge)}.cols i{flex:1 1 0;background:var(--blue);min-height:1px;border-radius:2px 2px 0 0;opacity:.85}.cols i.now{background:var(--now)}
.axis{display:flex;justify-content:space-between;font-size:.72rem;color:var(--muted)}
.feed{display:grid;gap:10px}.day{font-size:.8rem;font-weight:700;color:var(--muted);letter-spacing:.06em;text-transform:uppercase;margin-top:6px}
.card{border:1px solid var(--edge);border-left:4px solid var(--blue);border-radius:8px;padding:10px 12px;display:grid;gap:4px;background:var(--panel)}
.card.e{border-left-color:var(--now)}.card.p{border-left-color:#f2c48a}.chip.p{background:#FFF4E6;color:#9a4b00}.card .rs{font-size:.76rem;color:#9a4b00}.card .h{display:flex;flex-wrap:wrap;gap:6px 10px;align-items:center;font-weight:600}.card .m{font-size:.82rem;color:var(--muted);line-height:1.45}
.chip{font-size:.7rem;font-weight:700;border-radius:10px;padding:2px 8px;background:var(--tint2);color:var(--navy)}.chip.e{background:#FDEBDD;color:#9a4b00}.chip.o{background:var(--green);color:#2A4A1F}
.card a{color:var(--blue);font-size:.82rem}
.clock{display:flex;align-items:baseline;justify-content:space-between}.clock .d{font-size:2rem;font-weight:700;color:var(--now)}.clock .n{font-size:.8rem;color:var(--muted)}
.race{position:relative;height:290px}.row{position:absolute;left:0;right:0;height:30px;display:grid;grid-template-columns:minmax(0,34%) 1fr;gap:8px;align-items:center;transition:transform .5s ease}.row .l{text-align:right;font-size:.82rem;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}.row .t{position:relative;height:16px}.row .b{position:absolute;left:0;top:0;height:100%;background:var(--blue);border-radius:0 3px 3px 0}.row .n{position:absolute;top:-1px;padding-left:6px;font-size:.8rem;font-weight:600}
.ctl{display:flex;gap:8px;align-items:center;flex-wrap:wrap}.ctl button{font:600 .85rem var(--font);background:var(--blue);color:#fff;border:0;border-radius:6px;padding:8px 14px;cursor:pointer}.ctl input[type=range]{flex:1 1 200px;accent-color:var(--now)}
.chat{display:grid;gap:10px}.msgs{display:grid;gap:8px;max-height:420px;overflow:auto}.msg{padding:10px 12px;border-radius:10px;max-width:85%;line-height:1.5;font-size:.9rem}.msg.q{background:var(--tint);justify-self:end}.msg.a{background:var(--panel);border:1px solid var(--edge)}.msg table{border-collapse:collapse;font-size:.82rem;margin-top:6px}.msg td{padding:2px 8px;border-bottom:1px solid var(--edge)}
.ask{display:flex;gap:8px}.ask button{font:600 .9rem var(--font);background:var(--navy);color:#fff;border:0;border-radius:6px;padding:8px 14px;cursor:pointer}
.sugg{display:flex;flex-wrap:wrap;gap:6px}.sugg button{font:.8rem var(--font);background:var(--tint);color:var(--navy);border:1px solid var(--edge);border-radius:14px;padding:4px 10px;cursor:pointer}
.small{font-size:.78rem;color:var(--muted);line-height:1.5}
.tabs{display:flex;flex-wrap:wrap;gap:6px}.tabs button{font:600 .8rem var(--font);background:var(--tint);color:var(--navy);border:1px solid var(--edge);border-radius:14px;padding:5px 12px;cursor:pointer}.tabs button.on{background:var(--navy);color:#fff;border-color:var(--navy)}
.tblw{overflow:auto;max-height:70vh}table.src{width:100%;font-size:.8rem}table.src th{position:sticky;top:0;background:var(--panel);text-align:left;padding:6px 8px;border-bottom:2px solid var(--edge);color:var(--muted);font-weight:600}table.src td{padding:5px 8px;border-bottom:1px solid var(--edge);vertical-align:top}table.src td.n{text-align:right;font-variant-numeric:tabular-nums}table.src a{color:var(--blue);text-decoration:none}
.ecb{display:flex;flex-direction:row;flex-wrap:wrap;justify-content:space-between;align-items:center;gap:10px}.ecb h3{margin:0}.mini{display:grid;gap:3px;font-size:.74rem;font-weight:600;color:var(--muted);min-width:260px}.nf{display:flex;gap:8px;border:0;padding:0}.nf .mini{min-width:150px}.hl{background:var(--tint)}.ncard{border:1px solid var(--edge);border-radius:8px;padding:10px 12px;display:grid;gap:4px;background:var(--panel)}.ncard .h{display:flex;flex-wrap:wrap;gap:6px 10px;align-items:center}.ncard .t{font-weight:600;color:var(--navy);text-decoration:none}.ncard .t:hover{text-decoration:underline}.ncard .m{font-size:.82rem;color:var(--muted);line-height:1.45}.chip.k{background:var(--tint2);color:var(--navy)}.chip.off{background:var(--green);color:#2A4A1F}.chip.int{background:#EDE7F6;color:#4A2B7A}.chip.n{background:#EEE;color:#555}.compact .card{padding:8px 10px}.compact .card .m{display:none}
.reset{font:600 .82rem var(--font);color:var(--navy);background:transparent;border:1px solid var(--edge);border-radius:6px;padding:8px 12px;cursor:pointer;align-self:end;white-space:nowrap}.reset:hover{background:var(--tint)}
.help{max-width:900px;line-height:1.55}.help[hidden]{display:none}.help h4{margin:14px 0 4px;font-size:.95rem;color:var(--navy)}.help p,.help ul{margin:0 0 6px;font-size:.9rem}.help ul{padding-left:20px}.help li{margin:3px 0}
.go{font:600 .85rem var(--font);background:var(--navy);color:#fff;border:0;border-radius:6px;padding:8px 14px;cursor:pointer}

/* Motion board: dark operations-room look, scoped to its page */
#p-motion:not([hidden]){display:block}
.mo{background:#0b1420;color:#e8eef5;border-radius:12px;padding:16px;display:grid;gap:12px;font-family:var(--font)}
.mo *{box-sizing:border-box}
.mo .hd{display:flex;flex-wrap:wrap;justify-content:space-between;align-items:end;gap:8px}
.mo .kick{font-size:.72rem;letter-spacing:.14em;text-transform:uppercase;color:#8ea0b5;font-weight:600}
.mo h3{margin:2px 0 0;font-size:1.6rem;color:#fff;font-weight:700}
.mo .clk{text-align:right}.mo .clk .d{font-size:2.2rem;font-weight:700;color:#ff8a3d;line-height:1;font-variant-numeric:tabular-nums}.mo .clk .n{font-size:.72rem;color:#8ea0b5;letter-spacing:.1em;text-transform:uppercase}
.mo .grid{display:grid;gap:12px;grid-template-columns:repeat(12,minmax(0,1fr))}
.mo .pt{background:#111d2c;border:1px solid #1f3047;border-radius:10px;padding:12px 14px;min-width:0;display:grid;gap:8px;align-content:start}
.mo .pt h4{margin:0;font-size:.72rem;letter-spacing:.14em;text-transform:uppercase;color:#8ea0b5;font-weight:600}
.mo .k{grid-column:span 4;display:flex;justify-content:space-between;align-items:baseline}.mo .k .v{font-size:2.2rem;font-weight:700;font-variant-numeric:tabular-nums;color:#fff}
.mo .mp{grid-column:span 7;grid-row:span 2}.mo .mapbox{position:relative;border-radius:6px;overflow:hidden;background:#0d1a29;aspect-ratio:2/1}.mo canvas{display:block;width:100%;height:100%}
.mo .lg{display:flex;gap:14px;flex-wrap:wrap;color:#8ea0b5;font-size:.76rem}.mo .lg i{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:6px;vertical-align:-1px}
.mo .rc{grid-column:span 5}.mo .rows{position:relative;height:200px}
.mo .row{position:absolute;left:0;right:0;height:30px;display:grid;grid-template-columns:minmax(70px,32%) 1fr;align-items:center;gap:10px;transition:transform .55s cubic-bezier(.3,.7,.2,1),opacity .4s}
.mo .row .l{font-size:.85rem;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;text-align:right;color:#e8eef5}.mo .row .t{position:relative;height:18px}.mo .row .b{position:absolute;left:0;top:0;height:100%;border-radius:0 3px 3px 0;background:#5b9bf0;min-width:2px}.mo .row .n{position:absolute;top:0;font-size:.85rem;font-weight:700;line-height:18px;padding-left:6px;white-space:nowrap;color:#fff}
.mo .rc.c .b{background:#3fc1b0}
.mo .dy{grid-column:span 12}.mo .cb{position:relative;height:120px;display:flex;align-items:end;gap:3px;border-bottom:1px solid #1f3047}.mo .cb i{flex:1 1 0;min-width:0;background:#2a4668;border-radius:2px 2px 0 0;height:0}.mo .cb i.on{background:#5b9bf0}.mo .cb i.now{background:#ff8a3d}
.mo .ax{display:flex;justify-content:space-between;color:#8ea0b5;font-size:.72rem}
.mo .bar{display:flex;align-items:center;gap:12px;flex-wrap:wrap;background:#111d2c;border:1px solid #1f3047;border-radius:10px;padding:10px 14px}
.mo .bar button{font:600 .9rem var(--font);color:#e8eef5;background:#1b2e45;border:1px solid #2c4666;border-radius:8px;padding:8px 14px;cursor:pointer;min-height:40px}.mo .bar #m-play{background:#ff8a3d;color:#1a0f06;border-color:#ff8a3d;min-width:92px}
.mo .bar input[type=range]{flex:1 1 200px;min-width:0;accent-color:#ff8a3d;height:28px}
.mo .nt{color:#8ea0b5;font-size:.76rem;line-height:1.5;margin:0}
@media (max-width:980px){.mo .k{grid-column:span 12}.mo .mp,.mo .rc{grid-column:span 12}.mo .mp{grid-row:auto}}
@media (max-width:980px){.s3,.s4{grid-column:span 6}.s8,.s6{grid-column:span 12}}
@media (max-width:720px){.wrap{grid-template-columns:minmax(0,1fr)}.nav{position:static;flex-direction:row;flex-wrap:wrap;min-height:0}.nav>button{flex:1 1 auto}.brand,.lang,.nav .note{flex-basis:100%}.page>*{grid-column:span 12!important}}
</style>
</head>
<body>
<header class="top">
  <div class="t" data-i="title">Open Source Seizure Watch</div>
  <form class="search" id="qform"><input type="search" id="q" data-ph="ph_q" placeholder="Search cases and news: country, commodity, platform, keyword…"><button type="button" id="q-clear" aria-label="Clear">×</button></form>
  <span class="badge" data-i="badge">Prototype · open source news reports, not official statistics</span>
</header>
<div class="wrap">
  <nav class="nav" aria-label="Pages">
    <div class="brand"><div class="ttl" data-i="nav_title">Seizure Watch</div></div>
    <div class="lang"><button type="button" data-l="en" aria-pressed="true">EN</button><button type="button" data-l="fr" aria-pressed="false">FR</button><button type="button" data-l="es" aria-pressed="false">ES</button></div>
    <button type="button" data-p="watch2" aria-current="page" data-i="p_watch2">E-commerce watch</button>
    <button type="button" data-p="ecom" data-i="p_ecom">E-commerce seizures</button>
    <button type="button" data-p="overview" data-i="p_overview">All seizures</button>
    <button type="button" data-p="watch" data-i="p_watch">Daily watch</button>
    <button type="button" data-p="motion" data-i="p_motion">30 days in motion</button>
    <button type="button" data-p="ask" data-i="p_ask">Ask the data</button>
    <button type="button" data-p="sources" data-i="p_sources">Sources</button>
    <button type="button" data-p="help" data-i="p_help">How to use</button>
    <div class="note" id="srcline"></div>
  </nav>
  <main class="main">
    <section class="tile filters" id="filters">
      <label><span data-i="f_period">Period</span><select id="f-per"><option value="30" data-i="o30">Last 30 days</option><option value="90" data-i="o90">Last 90 days</option><option value="365" data-i="o365">Last 12 months</option><option value="0" selected data-i="oall">All</option></select></label>
      <label><span data-i="f_scope">Scope</span><select id="f-scope"><option value="all" data-i="s_all">All seizures</option><option value="p" data-i="s_p">E-commerce, possible included (1 signal or more)</option><option value="e" data-i="s_e">E-commerce confirmed (2 signals or more)</option></select></label>
      <label><span data-i="f_com">Commodity</span><select id="f-com"></select></label>
      <label><span data-i="f_ctry">Country of seizure</span><select id="f-ctry"></select></label>
      <button type="button" class="reset" id="f-reset" data-i="b_reset">Reset filters</button>
      <button type="button" class="reset" id="f-export" data-i="b_export">Download selection</button>
    </section>

    <section class="page" id="p-watch2">
      <div class="tile s12 ecb"><div><h3 data-i="t_w2">E-commerce watch</h3><div class="sub" data-i="t_w2_sub">what the open web says about e-commerce enforcement: reports, regulation, operations, trends and seizure cases, collected every night</div></div>
        <div class="filters nf"><label class="mini"><span data-i="f_ntype">Type</span><select id="n-type"><option value="" data-i="all_m">All</option><option value="Operation" data-i="nt_op">Operation</option><option value="Regulation" data-i="nt_reg">Regulation</option><option value="Report" data-i="nt_rep">Report</option><option value="Seizure" data-i="nt_sz">Seizure</option><option value="Trend" data-i="nt_tr">Trend</option></select></label>
        <label class="mini"><span data-i="f_nnat">Source</span><select id="n-nat"><option value="" data-i="all_f">All</option><option value="official" data-i="nn_off">Official</option><option value="international" data-i="nn_int">International organisation</option><option value="media" data-i="nn_med">Media</option></select></label>
        <label class="mini"><span data-i="f_nlang">Language</span><select id="n-lang"><option value="" data-i="all_f">All</option><option value="en">EN</option><option value="fr">FR</option><option value="es">ES</option></select></label><button type="button" class="reset" id="n-reset" data-i="b_reset">Reset filters</button><button type="button" class="reset" id="n-export" data-i="b_export">Download selection</button></div></div>
      <div class="tile s12 hl" id="n-curated-tile"><h3 data-i="t_curated">Highlights</h3><div class="sub" data-i="t_curated_sub">selected by the editors</div><div class="feed" id="n-curated"></div></div>
      <div class="tile s8"><h3 data-i="t_news">Latest news</h3><div class="sub" id="n-count"></div><div class="feed" id="n-feed"></div></div>
      <div class="tile s4"><h3 data-i="t_elatest">Latest e-commerce cases</h3><div class="sub" data-i="t_elatest_sub">from the seizure watch, one signal or more</div><div class="feed compact" id="n-cases"></div><button type="button" class="go" id="n-more" data-i="b_more" style="margin-top:8px">See all e-commerce seizures</button></div>
    </section>

    <section class="page" id="p-ecom">
      <div class="tile s12 ecb"><div><h3 data-i="t_ecom">E-commerce related seizures published in open sources</h3><div class="sub" data-i="t_ecom_sub">cases carrying at least one e-commerce signal: postal or express mode, online platform or marketplace, explicit e-commerce wording, sale through a social network</div></div>
        <label class="mini"><span data-i="f_min">Confidence</span><select id="f-min"><option value="1" data-i="m1">1 signal or more (possible included)</option><option value="2" data-i="m2">2 signals or more (confirmed)</option></select></label></div>
      <div class="tile s3 kpi"><span class="v" id="e-k1">–</span><span class="k" data-i="ek_cases">E-commerce cases</span></div>
      <div class="tile s3 kpi"><span class="v" id="e-k2">–</span><span class="k" data-i="ek_conf">Confirmed (2 signals or more)</span></div>
      <div class="tile s3 kpi"><span class="v" id="e-k3">–</span><span class="k" data-i="ek_share">Share of all published seizures</span></div>
      <div class="tile s3 kpi"><span class="v" id="e-k4">–</span><span class="k" data-i="k_ctry">Countries</span></div>
      <div class="tile s12"><h3 data-i="t_eweeks">E-commerce cases per week</h3><div class="cols" id="e-weeks"></div><div class="axis"><span id="e-ax0"></span><span id="e-ax1"></span></div></div>
      <div class="tile s6"><h3 data-i="t_com">Cases by commodity</h3><div class="bars" id="e-com"></div></div>
      <div class="tile s6"><h3 data-i="t_ctry">Cases by country of seizure</h3><div class="bars" id="e-ctry"></div></div>
      <div class="tile s4"><h3 data-i="t_sig">Signals found</h3><div class="sub" data-i="t_sig_sub">a case can carry several</div><div class="bars e" id="e-sig"></div></div>
      <div class="tile s4"><h3 data-i="t_conv">Conveyance</h3><div class="bars" id="e-conv"></div></div>
      <div class="tile s4"><h3 data-i="t_chan">Named channels</h3><div class="sub" data-i="t_chan_sub">platforms, marketplaces and apps named in the reports</div><div class="bars e" id="e-chan"></div></div>
      <div class="tile s12"><div class="ecb"><h3 data-i="t_elatest">Latest e-commerce cases</h3><button type="button" class="go" id="e-motion" data-i="b_emotion">See the last 30 days in motion</button></div><div class="feed" id="e-feed"></div></div>
    </section>

    <section class="page" id="p-overview">
      <div class="tile s3 kpi"><span class="v" id="k1">–</span><span class="k" data-i="k_reports">Published cases</span></div>
      <div class="tile s3 kpi"><span class="v" id="k2">–</span><span class="k" data-i="k_e">E-commerce cases (1 signal or more)</span></div>
      <div class="tile s3 kpi"><span class="v" id="k3">–</span><span class="k" data-i="k_share">E-commerce share</span></div>
      <div class="tile s3 kpi"><span class="v" id="k4">–</span><span class="k" data-i="k_ctry">Countries</span></div>
      <div class="tile s12"><h3 data-i="t_weeks">Published cases per week</h3><div class="cols" id="o-weeks"></div><div class="axis"><span id="ax0"></span><span id="ax1"></span></div></div>
      <div class="tile s6"><h3 data-i="t_com">Cases by commodity</h3><div class="bars" id="o-com"></div></div>
      <div class="tile s6"><h3 data-i="t_ctry">Cases by country of seizure</h3><div class="bars" id="o-ctry"></div></div>
      <div class="tile s6"><h3 data-i="t_conv">Conveyance</h3><div class="bars e" id="o-conv"></div></div>
      <div class="tile s6"><h3 data-i="t_src">Source type</h3><div class="sub" data-i="t_src_sub">official Customs and police sources versus media</div><div class="bars" id="o-src"></div></div>
    </section>

    <section class="page" id="p-watch" hidden>
      <div class="tile s12"><h3 data-i="t_watch">Daily watch</h3><div class="sub" data-i="t_watch_sub">newest first · every card links to the original article · refreshed automatically each day</div><div class="feed" id="feed"></div></div>
    </section>

    <section class="page" id="p-motion" hidden>
      <div class="mo">
        <div class="hd"><div><div class="kick" data-i="mo_kick">Seizure Watch · open-source reports</div><h3 data-i="t_motion">The last 30 days, in motion</h3></div><div class="clk"><div class="d" id="m-date">–</div><div class="n" id="m-day"></div></div></div>
        <div class="grid">
          <div class="pt k"><h4 data-i="k_reports">Published cases</h4><span class="v" id="m-k1">0</span></div>
          <div class="pt k"><h4 data-i="k_ctry">Countries</h4><span class="v" id="m-k3">0</span></div>
          <div class="pt k"><h4 data-i="k_tonnes">Tonnes stated</h4><span class="v" id="m-k2">0</span></div>
          <div class="pt mp"><h4 data-i="t_where">Where it happened</h4><div class="mapbox"><canvas id="m-map"></canvas></div><div class="lg"><span><i style="background:#ff8a3d"></i><span data-i="lg_new">new report</span></span><span><i style="background:#7fb4ff"></i><span data-i="lg_old">earlier in the period (points stay on the map)</span></span><span id="m-noloc"></span></div></div>
          <div class="pt rc"><h4 data-i="t_race_c">What is being seized</h4><div class="rows" id="race-c"></div></div>
          <div class="pt rc c"><h4 data-i="t_race_k">Where it is reported</h4><div class="rows" id="race-k"></div></div>
          <div class="pt dy"><h4 data-i="t_perday">Cases per day</h4><div class="cb" id="m-cols"></div><div class="ax"><span id="m-ax0"></span><span id="m-ax1"></span></div></div>
        </div>
        <div class="bar"><button type="button" id="m-play" data-i="b_play">Play</button><button type="button" id="m-replay" data-i="b_replay">Replay</button><input type="range" id="m-scrub" min="0" max="3000" value="3000" aria-label="Day"><button type="button" id="m-speed">1×</button></div>
        <p class="nt" data-i="m_note">Counts are news reports, not official seizure statistics; one seizure can be reported more than once. Tonnes are only those stated in a report.</p>
      </div>
    </section>

    <section class="page" id="p-sources" hidden>
      <div class="tile s12 ecb"><div><h3 data-i="t_srcp">Sources monitored</h3><div class="sub" data-i="t_srcp_sub">the open sources the watch draws on: official press rooms, international organisations and think tanks, the news outlets that report seizures, and the search queries run every night in the main Google News editions</div></div>
        <button type="button" class="go" id="src-dl" data-i="b_dl_src">Download this list</button></div>
      <div class="tile s3 kpi"><span class="v" id="s-k1">–</span><span class="k" data-i="sk_off">Official and institutional sources</span></div>
      <div class="tile s3 kpi"><span class="v" id="s-k2">–</span><span class="k" data-i="sk_ctry">Countries and territories</span></div>
      <div class="tile s3 kpi"><span class="v" id="s-k3">–</span><span class="k" data-i="sk_med">News outlets with 10 cases or more</span></div>
      <div class="tile s3 kpi"><span class="v" id="s-k4">–</span><span class="k" data-i="sk_lang">Languages searched</span></div>
      <div class="tile s12">
        <div class="tabs" id="src-tabs"><button type="button" data-t="off" class="on" data-i="st_off">Official sources</button><button type="button" data-t="med" data-i="st_med">News outlets</button><button type="button" data-t="qry" data-i="st_qry">Search queries</button><button type="button" data-t="edi" data-i="st_edi">Google News editions</button></div>
        <p class="small" id="src-note" data-i="src_note">The search field at the top filters this list. "Cases" counts the seizure cases extracted from this source by the watch itself since August 2026; a zero means the source is monitored but has not yet produced a report that the rules recognised.</p>
        <div class="tblw"><table class="src" id="src-tbl"></table></div>
      </div>
    </section>

    <section class="page" id="p-help" hidden>
      <div class="tile s12 help" lang="en" data-help="en">
        <h3>How to use this site</h3>
        <h4>What it is</h4>
        <p>A public watch of seizures and e-commerce enforcement news, built from open sources only: Customs and police press releases, international organisations and news media. Facts are extracted automatically by rules, without human validation. The site is rebuilt every night. It is a demonstration product and carries no official statistics.</p>
        <h4>The pages</h4>
        <ul>
          <li><b>E-commerce watch</b>: the home page. Highlights chosen by the editors, then the latest news on e-commerce enforcement (operations, regulation, reports, trends, seizure cases) and the latest e-commerce seizure cases. Filter by type, source and language.</li>
          <li><b>E-commerce seizures</b>: the seizure cases carrying at least one e-commerce signal, with counters, trends by week, commodity, country, conveyance, named channels, and the latest cases.</li>
          <li><b>All seizures</b>: every published seizure case, whatever the commodity, for context. The share of e-commerce is read against this whole.</li>
          <li><b>Daily watch</b>: all cases, newest first, one card each with the link to the original article.</li>
          <li><b>30 days in motion</b>: an animated replay of the last 30 days. Press Play.</li>
          <li><b>Ask the data</b>: questions in plain words about the cases loaded in the page.</li>
          <li><b>Sources</b>: the list of official sources, news outlets, search queries and languages the watch relies on, with the number of cases each one produced.</li>
        </ul>
        <h4>The e-commerce score</h4>
        <p>Each case receives 0 to 3 points, one per signal found in the text available: postal or express mode, an online platform or marketplace named, explicit e-commerce wording, a sale through a social network or messaging app. One signal means <b>possible</b>; two or more means <b>confirmed</b>. The reasons are printed on each card. The score works on headlines and short summaries, so it is cautious: many genuine e-commerce cases only reach one signal.</p>
        <h4>Searching, sharing, downloading</h4>
        <ul>
          <li><b>Search</b>: the field at the top works on every page. Several words must all be present. Accents and capitals do not matter. It covers titles, countries, commodities, products, sources, conveyance, concealment, origin and destination.</li>
          <li><b>Share a view</b>: the page address follows your choices (page, language, filters, search). Copy it from the browser and send it: the recipient opens exactly the same view.</li>
          <li><b>Download</b>: "Download selection" produces a spreadsheet of the cases or news currently displayed, with their links.</li>
          <li><b>Reset filters</b> clears every filter and the search.</li>
        </ul>
        <h4>Classification</h4>
        <p>Commodities and drugs follow a standard Customs classification of seizure data: for drugs, a category (Cannabis, Cocaine, Opioids and Opiates, Psychotropic substances, New Psychoactive Substances, Khat) and, when known, level 1 (Captagon, Fentanyl, MDMA...). Countries follow the standard list of Customs territories.</p>
        <h4>Limits</h4>
        <ul>
          <li>Counts are news reports, not seizure statistics: one seizure can be reported several times, and large seizures are over-represented in the press.</li>
          <li>Around one case in five has no stated country; quantities are those printed in the reports.</li>
          <li>Every fact can be wrong. Verify through the link before any use.</li>
          <li>Cite as "open source news article", never as official statistics.</li>
        </ul>
        <h4>Contact</h4>
        <p>Remarks, missing sources and corrections: contact the site editors.</p>
      </div>
      <div class="tile s12 help" lang="fr" data-help="fr" hidden>
        <h3>Comment utiliser ce site</h3>
        <h4>Ce que c'est</h4>
        <p>Une veille publique des saisies et de l'actualité de la lutte contre la fraude e-commerce, construite uniquement à partir de sources ouvertes : communiqués des douanes et des polices, organisations internationales, médias. Les faits sont extraits automatiquement par des règles, sans validation humaine. Le site est reconstruit chaque nuit. C'est un produit de démonstration ; il ne contient aucune statistique officielle.</p>
        <h4>Les pages</h4>
        <ul>
          <li><b>Veille e-commerce</b> : la page d'accueil. Les éléments à la une choisis par les éditeurs, puis les dernières actualités de la lutte contre la fraude e-commerce (opérations, réglementation, rapports, tendances, cas de saisie) et les derniers cas de saisie e-commerce. Filtres par type, source et langue.</li>
          <li><b>Saisies e-commerce</b> : les cas portant au moins un signal e-commerce, avec compteurs, évolution par semaine, marchandise, pays, transport, canaux nommés, et les derniers cas.</li>
          <li><b>Toutes les saisies</b> : tous les cas publiés, quelle que soit la marchandise, pour le contexte. La part du e-commerce se lit par rapport à cet ensemble.</li>
          <li><b>Veille du jour</b> : tous les cas, du plus récent au plus ancien, une carte par cas avec le lien vers l'article d'origine.</li>
          <li><b>30 jours en mouvement</b> : un rejeu animé des 30 derniers jours. Appuyer sur Lecture.</li>
          <li><b>Interroger les données</b> : des questions en langage courant sur les cas chargés dans la page.</li>
          <li><b>Sources</b> : la liste des sources officielles, médias, requêtes et langues sur lesquels la veille s'appuie, avec le nombre de cas produits par chacune.</li>
        </ul>
        <h4>Le score e-commerce</h4>
        <p>Chaque cas reçoit 0 à 3 points, un par signal trouvé dans le texte disponible : mode postal ou express, plateforme ou marketplace en ligne nommée, vocabulaire e-commerce explicite, vente via un réseau social ou une messagerie. Un signal signifie <b>possible</b> ; deux ou plus, <b>confirmé</b>. Les raisons sont écrites sur chaque carte. Le score travaille sur des titres et de courts résumés, il est donc prudent : beaucoup de vrais cas e-commerce n'atteignent qu'un signal.</p>
        <h4>Chercher, partager, télécharger</h4>
        <ul>
          <li><b>Recherche</b> : le champ en haut agit sur toutes les pages. Plusieurs mots doivent tous être présents. Accents et majuscules sont ignorés. Elle couvre titres, pays, marchandises, produits, sources, transport, dissimulation, origine et destination.</li>
          <li><b>Partager une vue</b> : l'adresse de la page suit vos choix (page, langue, filtres, recherche). Copiez-la depuis le navigateur et envoyez-la : le destinataire ouvre exactement la même vue.</li>
          <li><b>Télécharger</b> : "Télécharger la sélection" produit un tableur des cas ou des actualités affichés, avec leurs liens.</li>
          <li><b>Réinitialiser les filtres</b> efface tous les filtres et la recherche.</li>
        </ul>
        <h4>Classification</h4>
        <p>Les marchandises et les drogues suivent une classification douanière standard des données de saisies : pour les drogues, une catégorie (Cannabis, Cocaïne, Opioïdes et opiacés, Substances psychotropes, Nouvelles substances psychoactives, Khat) et, quand il est connu, le niveau 1 (Captagon, Fentanyl, MDMA...). Les pays suivent la liste standard des territoires douaniers.</p>
        <h4>Limites</h4>
        <ul>
          <li>Les chiffres sont des articles de presse, pas des statistiques de saisies : une même saisie peut être rapportée plusieurs fois, et les grosses saisies sont surreprésentées dans la presse.</li>
          <li>Environ un cas sur cinq n'a pas de pays indiqué ; les quantités sont celles imprimées dans les articles.</li>
          <li>Tout fait peut être erroné. Vérifier via le lien avant tout usage.</li>
          <li>Citer comme « open source news article », jamais comme statistique officielle.</li>
        </ul>
        <h4>Contact</h4>
        <p>Remarques, sources manquantes et corrections : contacter les éditeurs du site.</p>
      </div>
      <div class="tile s12 help" lang="es" data-help="es" hidden>
        <h3>Cómo usar este sitio</h3>
        <h4>Qué es</h4>
        <p>Una vigilancia pública de incautaciones y de noticias sobre el control del e-commerce, construida únicamente a partir de fuentes abiertas: comunicados de aduanas y policía, organizaciones internacionales y medios. Los hechos se extraen automáticamente mediante reglas, sin validación humana. El sitio se reconstruye cada noche. Es un producto de demostración; no contiene estadísticas oficiales.</p>
        <h4>Las páginas</h4>
        <ul>
          <li><b>Vigilancia e-commerce</b>: la página de inicio. Destacados elegidos por los editores, luego las últimas noticias sobre el control del e-commerce (operaciones, regulación, informes, tendencias, casos de incautación) y los últimos casos e-commerce. Filtros por tipo, fuente e idioma.</li>
          <li><b>Incautaciones e-commerce</b>: los casos con al menos una señal e-commerce, con contadores, evolución por semana, mercancía, país, transporte, canales mencionados y últimos casos.</li>
          <li><b>Todas las incautaciones</b>: todos los casos publicados, sea cual sea la mercancía, como contexto. La proporción de e-commerce se lee respecto a este conjunto.</li>
          <li><b>Vigilancia diaria</b>: todos los casos, del más reciente al más antiguo, una tarjeta por caso con el enlace al artículo original.</li>
          <li><b>30 días en movimiento</b>: una repetición animada de los últimos 30 días. Pulse Reproducir.</li>
          <li><b>Preguntar a los datos</b>: preguntas en lenguaje corriente sobre los casos cargados en la página.</li>
          <li><b>Fuentes</b>: la lista de fuentes oficiales, medios, consultas e idiomas en que se apoya la vigilancia, con el número de casos producidos por cada una.</li>
        </ul>
        <h4>La puntuación e-commerce</h4>
        <p>Cada caso recibe de 0 a 3 puntos, uno por señal encontrada en el texto disponible: modo postal o exprés, plataforma o marketplace en línea mencionado, vocabulario e-commerce explícito, venta a través de una red social o mensajería. Una señal significa <b>posible</b>; dos o más, <b>confirmado</b>. Las razones figuran en cada tarjeta. La puntuación trabaja con títulos y resúmenes breves, por lo que es prudente: muchos casos e-commerce reales solo alcanzan una señal.</p>
        <h4>Buscar, compartir, descargar</h4>
        <ul>
          <li><b>Búsqueda</b>: el campo superior actúa en todas las páginas. Varias palabras deben estar todas presentes. Acentos y mayúsculas no importan. Cubre títulos, países, mercancías, productos, fuentes, transporte, ocultación, origen y destino.</li>
          <li><b>Compartir una vista</b>: la dirección de la página sigue sus elecciones (página, idioma, filtros, búsqueda). Cópiela del navegador y envíela: el destinatario abre exactamente la misma vista.</li>
          <li><b>Descargar</b>: "Descargar la selección" produce una hoja de cálculo con los casos o noticias mostrados, con sus enlaces.</li>
          <li><b>Restablecer filtros</b> borra todos los filtros y la búsqueda.</li>
        </ul>
        <h4>Clasificación</h4>
        <p>Las mercancías y las drogas siguen una clasificación aduanera estándar de los datos de incautaciones: para las drogas, una categoría (Cannabis, Cocaína, Opioides y opiáceos, Sustancias psicotrópicas, Nuevas sustancias psicoactivas, Khat) y, cuando se conoce, el nivel 1 (Captagón, Fentanilo, MDMA...). Los países siguen la lista estándar de territorios aduaneros.</p>
        <h4>Límites</h4>
        <ul>
          <li>Las cifras son artículos de prensa, no estadísticas de incautaciones: una misma incautación puede aparecer varias veces, y las grandes incautaciones están sobrerrepresentadas en la prensa.</li>
          <li>Alrededor de uno de cada cinco casos no indica país; las cantidades son las publicadas en los artículos.</li>
          <li>Cualquier hecho puede ser erróneo. Verificar mediante el enlace antes de cualquier uso.</li>
          <li>Citar como "open source news article", nunca como estadística oficial.</li>
        </ul>
        <h4>Contacto</h4>
        <p>Observaciones, fuentes que faltan y correcciones: contactar a los editores del sitio.</p>
      </div>
    </section>

    <section class="page" id="p-ask" hidden>
      <div class="tile s12 chat"><h3 data-i="t_ask">Ask the data</h3><div class="sub" data-i="t_ask_sub">prototype: answers are computed from the cases loaded on this page; the production version would let a language model read the same table and answer in natural language</div>
        <div class="sugg" id="sugg"></div>
        <div class="msgs" id="msgs"></div>
        <form class="ask" id="askf"><input id="askq" autocomplete="off" data-ph="ph_ask" placeholder="Example: how many e-commerce cases in France?"><button type="submit" data-i="b_ask">Ask</button></form>
      </div>
    </section>
  </main>
</div>
<script src="vendor/d3.min.js"></script>
<script src="vendor/topojson.min.js"></script>
<script id="world" type="application/json">__WORLD__</script>
<script id="geo" type="application/json">__GEO__</script>
<script id="lbl" type="application/json">__LBL__</script>
<script id="news" type="application/json">__NEWS__</script>
<script id="data" type="application/json">__DATA__</script>
<script id="src" type="application/json">__SRC__</script>
<script>
(()=>{
const $=id=>document.getElementById(id);
const ALL=JSON.parse($("data").textContent).sort((a,b)=>a.d<b.d?1:-1);
const ASOF=ALL[0].d;
const I18N={en:{},es:{title:"Vigilancia de incautaciones en fuentes abiertas",unit:"",badge:"Prototipo · noticias de fuentes abiertas, no son estadísticas oficiales",nav_title:"Vigilancia de incautaciones",p_sources:"Fuentes",t_srcp:"Fuentes vigiladas",t_srcp_sub:"las fuentes abiertas de las que se nutre la vigilancia: salas de prensa oficiales, organizaciones internacionales y think tanks, medios que informan de incautaciones, y consultas lanzadas cada noche en las principales ediciones de Google News",b_dl_src:"Descargar esta lista",sk_off:"Fuentes oficiales e institucionales",sk_ctry:"Países y territorios",sk_med:"Medios con 10 casos o más",sk_lang:"Idiomas consultados",st_off:"Fuentes oficiales",st_med:"Medios",st_qry:"Consultas",st_edi:"Ediciones Google News",src_note:"El campo de búsqueda superior filtra esta lista. «Casos» cuenta los casos de incautación extraídos de esta fuente por la propia vigilancia desde agosto de 2026; un cero significa que la fuente está vigilada pero aún no ha producido un artículo reconocido por las reglas.",p_help:"Cómo usar el sitio",p_watch2:"Vigilancia e-commerce",t_w2:"Vigilancia e-commerce",t_w2_sub:"lo que dice la web abierta sobre el control del e-commerce: informes, regulación, operaciones, tendencias y casos de incautación, recopilados cada noche",f_ntype:"Tipo",all_m:"Todos",all_f:"Todas",nt_op:"Operación",nt_reg:"Regulación",nt_rep:"Informe",nt_sz:"Incautación",nt_tr:"Tendencia",f_nnat:"Fuente",nn_off:"Oficial",nn_int:"Organización internacional",nn_med:"Medios",f_nlang:"Idioma",t_curated:"Destacados",t_curated_sub:"selección de los editores",t_news:"Últimas noticias",t_elatest_sub:"de la vigilancia de incautaciones, una señal o más",b_more:"Ver todas las incautaciones e-commerce",b_reset:"Restablecer filtros",b_export:"Descargar la selección",ph_q:"Buscar en casos y noticias: país, mercancía, plataforma, palabra clave…",p_ecom:"Incautaciones e-commerce",p_overview:"Todas las incautaciones",t_ecom:"Incautaciones relacionadas con el e-commerce publicadas en fuentes abiertas",t_ecom_sub:"casos con al menos una señal e-commerce: modo postal o exprés, plataforma o marketplace en línea, vocabulario e-commerce explícito, venta a través de una red social",f_min:"Confianza",m1:"1 señal o más (posibles incluidos)",m2:"2 señales o más (confirmados)",ek_cases:"Casos e-commerce",ek_conf:"Confirmados (2 señales o más)",ek_share:"Proporción de todas las incautaciones publicadas",t_eweeks:"Casos e-commerce por semana",t_sig:"Señales encontradas",t_sig_sub:"un caso puede tener varias",t_chan:"Canales mencionados",t_chan_sub:"plataformas, marketplaces y aplicaciones citadas en los artículos",t_elatest:"Últimos casos e-commerce",b_emotion:"Ver los últimos 30 días en movimiento",p_watch:"Vigilancia diaria",p_motion:"30 días en movimiento",p_ask:"Preguntar a los datos",f_period:"Período",o30:"Últimos 30 días",o90:"Últimos 90 días",o365:"Últimos 12 meses",oall:"Todo",f_scope:"Alcance",s_all:"Todas las incautaciones",s_p:"E-commerce, posibles incluidos (1 señal o más)",s_e:"E-commerce confirmado (2 señales o más)",f_com:"Mercancía",f_ctry:"País de incautación",k_reports:"Casos publicados",k_e:"Casos e-commerce (1 señal o más)",k_share:"Proporción e-commerce",k_ctry:"Países",t_weeks:"Casos publicados por semana",t_com:"Casos por mercancía",t_ctry:"Casos por país de incautación",t_conv:"Medio de transporte",t_src:"Tipo de fuente",t_src_sub:"fuentes oficiales (aduanas, policía) frente a medios",t_watch:"Vigilancia diaria",t_watch_sub:"de más reciente a más antiguo · cada tarjeta enlaza al artículo original · actualizada automáticamente cada día",t_motion:"Los últimos 30 días, en movimiento",mo_kick:"Seizure Watch · informes de fuentes abiertas",k_tonnes:"Toneladas declaradas",t_where:"Dónde ocurrió",lg_new:"nuevo caso",lg_old:"antes en el período (los puntos permanecen en el mapa)",t_perday:"Casos por día",t_race_c:"Qué se incauta",t_race_k:"Dónde se publica",b_play:"Reproducir",b_replay:"Repetir",m_note:"Las cifras son artículos de prensa, no estadísticas oficiales; una misma incautación puede aparecer varias veces. Las toneladas son las indicadas en los artículos.",t_ask:"Preguntar a los datos",t_ask_sub:"prototipo: las respuestas se calculan a partir de los casos cargados en esta página; la versión final dejaría que un modelo de lenguaje lea la misma tabla y responda en lenguaje natural",b_ask:"Preguntar",ph_ask:"Ejemplo: ¿cuántos casos e-commerce en España?"},fr:{
title:"Veille des saisies en sources ouvertes",unit:"",badge:"Prototype · articles en sources ouvertes, pas de statistiques officielles",
nav_title:"Veille des saisies",p_sources:"Sources",t_srcp:"Sources surveillées",t_srcp_sub:"les sources ouvertes dont se nourrit la veille : salles de presse officielles, organisations internationales et think tanks, médias qui rapportent des saisies, et requêtes lancées chaque nuit dans les principales éditions de Google News",b_dl_src:"Télécharger cette liste",sk_off:"Sources officielles et institutionnelles",sk_ctry:"Pays et territoires",sk_med:"Médias avec 10 cas ou plus",sk_lang:"Langues interrogées",st_off:"Sources officielles",st_med:"Médias",st_qry:"Requêtes",st_edi:"Éditions Google News",src_note:"Le champ de recherche en haut filtre cette liste. « Cas » compte les cas de saisie extraits de cette source par la veille elle-même depuis août 2026 ; un zéro signifie que la source est surveillée mais n'a pas encore produit d'article reconnu par les règles.",p_help:"Mode d'emploi",p_watch2:"Veille e-commerce",t_w2:"Veille e-commerce",t_w2_sub:"ce que le web ouvert dit de la lutte contre la fraude e-commerce : rapports, réglementation, opérations, tendances et cas de saisie, collectés chaque nuit",f_ntype:"Type",all_m:"Tous",all_f:"Toutes",nt_op:"Opération",nt_reg:"Réglementation",nt_rep:"Rapport",nt_sz:"Saisie",nt_tr:"Tendance",f_nnat:"Source",nn_off:"Officielle",nn_int:"Organisation internationale",nn_med:"Médias",f_nlang:"Langue",t_curated:"À la une",t_curated_sub:"sélection des éditeurs",t_news:"Dernières actualités",t_elatest_sub:"issus de la veille des saisies, un signal ou plus",b_more:"Voir toutes les saisies e-commerce",b_reset:"Réinitialiser les filtres",b_export:"Télécharger la sélection",ph_q:"Rechercher dans les cas et les actualités : pays, marchandise, plateforme, mot-clé…",p_ecom:"Saisies e-commerce",p_overview:"Toutes les saisies",t_ecom:"Saisies liées au e-commerce publiées en sources ouvertes",t_ecom_sub:"cas portant au moins un signal e-commerce : mode postal ou express, plateforme ou marketplace en ligne, vocabulaire e-commerce explicite, vente via un réseau social",f_min:"Confiance",m1:"1 signal ou plus (possibles compris)",m2:"2 signaux ou plus (confirmés)",ek_cases:"Cas e-commerce",ek_conf:"Confirmés (2 signaux ou plus)",ek_share:"Part de toutes les saisies publiées",t_eweeks:"Cas e-commerce par semaine",t_sig:"Signaux trouvés",t_sig_sub:"un cas peut en porter plusieurs",t_chan:"Canaux nommés",t_chan_sub:"plateformes, marketplaces et applications citées dans les articles",t_elatest:"Derniers cas e-commerce",b_emotion:"Voir les 30 derniers jours en mouvement",p_watch:"Veille du jour",p_motion:"30 jours en mouvement",p_ask:"Interroger les données",
f_period:"Période",o30:"30 derniers jours",o90:"90 derniers jours",o365:"12 derniers mois",oall:"Tout",f_scope:"Périmètre",s_all:"Toutes les saisies",s_p:"E-commerce, possibles compris (1 signal ou plus)",s_e:"E-commerce confirmé (2 signaux ou plus)",f_com:"Marchandise",f_ctry:"Pays de saisie",
k_reports:"Cas publiés",k_e:"Cas e-commerce (1 signal ou plus)",k_share:"Part e-commerce",k_ctry:"Pays",t_weeks:"Cas publiés par semaine",t_com:"Cas par marchandise",t_ctry:"Cas par pays de saisie",t_conv:"Moyen de transport",t_src:"Type de source",t_src_sub:"sources officielles (douanes, police) contre médias",
t_watch:"Veille du jour",t_watch_sub:"du plus récent au plus ancien · chaque carte renvoie à l'article d'origine · actualisée automatiquement chaque jour",
t_motion:"Les 30 derniers jours, en mouvement",mo_kick:"Seizure Watch · articles en sources ouvertes",k_tonnes:"Tonnes déclarées",t_where:"Où cela s'est passé",lg_new:"nouveau cas",lg_old:"plus tôt dans la période (les points restent sur la carte)",t_perday:"Cas par jour",t_race_c:"Ce qui est saisi",t_race_k:"Où c'est publié",b_play:"Lecture",b_replay:"Rejouer",m_note:"Les chiffres sont des articles de presse, pas des statistiques officielles ; une même saisie peut être rapportée plusieurs fois. Les tonnes sont celles indiquées dans les articles.",
t_ask:"Interroger les données",t_ask_sub:"prototype : les réponses sont calculées à partir des cas chargés sur cette page ; la version finale laisserait un modèle de langage lire la même table et répondre en langage naturel",b_ask:"Demander",ph_ask:"Exemple : combien de cas e-commerce en France ?",
all:"All|Tous",ecom:"e-commerce",official:"official|officiel",media:"media|média",cases:"cases|cas",noData:"No data for these filters.|Aucune donnée pour ces filtres.",day:"Day|Jour",of:"of|sur"}};
document.querySelectorAll("[data-i]").forEach(el=>{I18N.en[el.dataset.i]=el.textContent});I18N.en.ph_ask=document.getElementById("askq").placeholder;I18N.en.ph_q=document.getElementById("q").placeholder;
let LANG="en";const T=k=>(I18N[LANG]&&I18N[LANG][k])||I18N.en[k]||k;
const W=(en,fr,es)=>LANG==="fr"?fr:LANG==="es"?(es||en):en;
const fmt=n=>Number(n).toLocaleString(LANG==="fr"?"fr-FR":LANG==="es"?"es-ES":"en-GB");
const MFULL={en:["January","February","March","April","May","June","July","August","September","October","November","December"],fr:["janvier","février","mars","avril","mai","juin","juillet","août","septembre","octobre","novembre","décembre"],es:["enero","febrero","marzo","abril","mayo","junio","julio","agosto","septiembre","octubre","noviembre","diciembre"]};
const dfull=d=>{if(!d)return"";const p=d.split("-"),m=MFULL[LANG][+p[1]-1];return LANG==="es"?+p[2]+" de "+m+" de "+p[0]:+p[2]+" "+m+" "+p[0]};
const esc=s=>String(s==null?"":s).replace(/[&<>"]/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;"}[c]));
const cnt=(arr,f)=>{const m=new Map();for(const x of arr){const k=f(x);if(!k)continue;m.set(k,(m.get(k)||0)+1)}return[...m].sort((a,b)=>b[1]-a[1]||String(a[0]).localeCompare(String(b[0])))};
const COM_FR={"Drugs":"Drogues","IPR":"DPI","Tobacco":"Tabac","Fauna and flora":"Faune et flore","Weapons and explosives":"Armes et explosifs","Medicine and pharmaceutical products":"Médicaments et produits pharmaceutiques","Currency":"Devises","Cultural objects":"Biens culturels","Beverages":"Boissons","Drug precursor chemicals":"Précurseurs chimiques","Other prohibitions and restrictions":"Autres prohibitions et restrictions","Tax and duty evasion":"Fraude fiscale et douanière","Radioactive and nuclear materials":"Matières radioactives et nucléaires","Pornography":"Pornographie"};
const _L=JSON.parse($("lbl").textContent),LBL=_L.lbl,SIG=_L.sig||{};
const reasons=e=>(e.er||[]).map(k=>tr(SIG[k]||k)).join(" · ");
const tr=v=>{if(!v||LANG==="en")return v;return String(v).split("; ").map(x=>{const h=LBL[x];return h?(h[LANG==="fr"?0:1]||x):x}).join("; ")};
const cl=tr;
function i18n(){document.querySelectorAll("[data-i]").forEach(el=>{el.textContent=T(el.dataset.i)});const q=$("askq");q.placeholder=T("ph_ask");$("q").placeholder=T("ph_q");document.documentElement.lang=LANG;document.querySelectorAll(".lang button").forEach(b=>b.setAttribute("aria-pressed",b.dataset.l===LANG));
$("srcline").textContent=W("Cases published in open sources (Customs and police press releases, specialized media), collected and classified automatically by the monitoring engine. Data to "+dfull(ASOF)+". Facts are read automatically and can be wrong: verify through the link. Cite as “open source news article”.","Cas publiés en sources ouvertes (communiqués des douanes et polices, médias spécialisés), collectés et classés automatiquement par le moteur de veille. Données au "+dfull(ASOF)+". Les faits peuvent être erronés : vérifier via le lien. Citer comme « open source news article ».","Casos publicados en fuentes abiertas (comunicados de aduanas y policía, medios especializados), recopilados y clasificados automáticamente por el motor de vigilancia. Datos a "+dfull(ASOF)+". Los hechos pueden ser erróneos: verificar mediante el enlace. Citar como “open source news article”.")}
function fillSel(el,vals,all){const cur=el.value;el.innerHTML='<option value="">'+all+'</option>'+vals.map(([v,n])=>'<option value="'+esc(v)+'">'+esc(cl(v))+' ('+fmt(n)+')</option>').join("");el.value=vals.some(v=>v[0]===cur)?cur:""}
function setup(){fillSel($("f-com"),cnt(ALL,e=>e.co),W("All","Toutes","Todas"));fillSel($("f-ctry"),cnt(ALL,e=>e.c),W("All","Tous","Todos"))}
const fold=v=>String(v==null?"":v).toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g,"");
const qtoks=()=>fold($("q").value).split(/\s+/).filter(Boolean);
const hit=(toks,fields)=>{if(!toks.length)return true;const h=fold(fields.join(" "));return toks.every(t=>h.includes(t))};
const caseHit=(e,toks)=>hit(toks,[e.mo,e.c,e.co,e.c1,e.c3,e.src,e.cv,e.cc,e.o,e.de,tr(e.c),tr(e.co),tr(e.c1),tr(e.c3)]);
function view(){const toks=qtoks();const per=+$("f-per").value,sc=$("f-scope").value,co=$("f-com").value,ct=$("f-ctry").value;const from=per?new Date(new Date(ASOF+"T00:00:00Z").getTime()-(per-1)*864e5).toISOString().slice(0,10):"";
return ALL.filter(e=>(!from||e.d>=from)&&(page==="ecom"||sc==="all"||(sc==="e"?(e.es||0)>=2:(e.es||0)>=1))&&(!co||e.co===co)&&(!ct||e.c===ct)&&caseHit(e,toks))}
function bars(el,entries,lab){if(!entries.length){el.innerHTML='<div class="small">'+W("No data for these filters.","Aucune donnée pour ces filtres.","Sin datos para estos filtros.")+'</div>';return}const max=entries[0][1];el.innerHTML=entries.map(([l,n])=>'<div class="bar"><span class="l" title="'+esc(l)+'">'+esc(lab?lab(l):l)+'</span><span class="t"><span class="b" style="width:'+(80*n/max).toFixed(1)+'%"></span><span class="n">'+fmt(n)+'</span></span></div>').join("")}
const wk=d=>{const t=new Date(d+"T00:00:00Z"),dow=(t.getUTCDay()+6)%7;return new Date(t.getTime()-dow*864e5).toISOString().slice(0,10)};
function weeks(el,rows,a0,a1){const m=new Map();rows.forEach(e=>{const k=wk(e.d);m.set(k,(m.get(k)||0)+1)});const ks=[...m.keys()].sort();if(!ks.length){el.innerHTML="";return}
const first=new Date(ks[0]+"T00:00:00Z"),last=new Date(ks[ks.length-1]+"T00:00:00Z"),all=[];for(let t=first;t<=last;t=new Date(t.getTime()+7*864e5))all.push(t.toISOString().slice(0,10));
const max=Math.max(...m.values());el.innerHTML=all.map(k=>'<i title="'+k+': '+(m.get(k)||0)+'" style="height:'+(100*(m.get(k)||0)/max).toFixed(1)+'%"></i>').join("");$(a0).textContent=all[0];$(a1).textContent=all[all.length-1]}
function overview(v){$("k1").textContent=fmt(v.length);const e=v.filter(x=>(x.es||0)>=1).length;$("k2").textContent=fmt(e);$("k3").textContent=v.length?Math.round(100*e/v.length)+(LANG==="en"?"%":" %"):"–";$("k4").textContent=fmt(new Set(v.map(x=>x.c).filter(Boolean)).size);
weeks($("o-weeks"),v,"ax0","ax1");bars($("o-com"),cnt(v,x=>x.co),cl);bars($("o-ctry"),cnt(v,x=>x.c).slice(0,20),tr);bars($("o-conv"),cnt(v,x=>x.cv),tr);
bars($("o-src"),cnt(v,x=>x.st==="customs"||x.st==="police"||x.st==="government_other"||x.st==="prosecution"?W("Official (Customs, police, prosecution)","Officielle (douane, police, parquet)","Oficial (Aduanas, policía, fiscalía)"):x.st==="international"?W("International organisation","Organisation internationale","Organización internacional"):W("Media and other","Médias et autres","Medios y otros")))}
function feed(v,target,limit){const rows=v.slice(0,limit||120);let last="",h="";rows.forEach(e=>{if(e.d!==last){last=e.d;h+='<div class="day">'+dfull(e.d)+'</div>'}
const off=e.st&&["customs","police","prosecution","government_other"].includes(e.st);
h+='<div class="card'+((e.es||0)>=2?" e":(e.es||0)===1?" p":"")+'"><div class="h"><span>'+esc(cl(e.co))+(e.c1?' · <span style="font-weight:400">'+esc(tr(e.c1))+(e.c3&&e.c3!==e.c1?' · '+esc(tr(e.c3)):"")+'</span>':"")+'</span><span class="chip">'+esc(e.c||"?")+'</span>'+((e.es||0)>=2?'<span class="chip e">e-commerce · '+e.es+'/3</span>':(e.es||0)===1?'<span class="chip p">'+W("e-commerce, possible","e-commerce, possible","e-commerce, posible")+' · 1/3</span>':"")+(off?'<span class="chip o">'+W("official source","source officielle","fuente oficial")+'</span>':"")+'</div>'
+'<div class="m">'+esc(e.mo||"")+(e.q?' · '+fmt(e.q)+' '+esc(e.u||""):"")+(e.cv?' · '+esc(tr(e.cv)):"")+(e.cc?' · '+esc(tr(e.cc)):"")+((e.o||e.de)?' · '+esc([tr(e.o),tr(e.de)].filter(Boolean).join(" → ")):"")+'</div>'
+((e.es||0)>=1?'<div class="m rs">'+esc(reasons(e))+'</div>':"")+(e.url?'<a href="'+esc(e.url)+'" target="_blank" rel="noopener noreferrer">'+esc(e.src||e.url)+'</a>':'')+'</div>'});
$(target||"feed").innerHTML=h||'<div class="small">'+W("No data for these filters.","Aucune donnée pour ces filtres.","Sin datos para estos filtros.")+'</div>'}
/* motion : horloge sur 30 jours, carte canvas, classements animés */
const N=30,DAYS=[];for(let i=N-1;i>=0;i--)DAYS.push(new Date(new Date(ASOF+"T00:00:00Z").getTime()-i*864e5).toISOString().slice(0,10));
const GEO=JSON.parse($("geo").textContent);
let MEV=[],perDay=[],mb=[],maxDay=1,motionScope="";
function buildMotion(){const sc=$("f-scope").value;motionScope=sc;
MEV=ALL.filter(e=>e.d>=DAYS[0]&&(sc==="all"||(sc==="e"?(e.es||0)>=2:(e.es||0)>=1))).map(e=>({d:e.d,di:DAYS.indexOf(e.d),it:e.c1||e.co,co:e.co,c:e.c,kg:e.u==="kg"?(e.q||0):0})).filter(e=>e.di>=0).sort((a,b)=>a.di-b.di);
perDay=new Array(N).fill(0);MEV.forEach(e=>perDay[e.di]++);const seen=new Array(N).fill(0);MEV.forEach(e=>{e.t=e.di+(seen[e.di]++ +.5)/perDay[e.di]});
const jit=(i,k)=>{const x=Math.sin(i*12.9898+k*78.233)*43758.5453;return x-Math.floor(x)-.5};
MEV.forEach((e,i)=>{const g=e.c&&GEO[e.c];e.ll=g?[g[1]+jit(i,1)*3.2,g[0]+jit(i,2)*2.4]:null;e.xy=(e.ll&&proj)?proj(e.ll):null});
$("m-cols").innerHTML=DAYS.map(()=>'<i></i>').join("");mb=[...$("m-cols").children];maxDay=Math.max(1,...perDay);
document.querySelector("#p-motion .kick").textContent=T("mo_kick")+(sc==="all"?"":" · "+(sc==="e"?W("e-commerce, confirmed","e-commerce, confirmés","e-commerce, confirmados"):W("e-commerce, possible included","e-commerce, possibles compris","e-commerce, posibles incluidos")));
resetState();clearRaces();}
const MON=["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"],MONF=["janv.","févr.","mars","avr.","mai","juin","juil.","août","sept.","oct.","nov.","déc."],MONS=["ene","feb","mar","abr","may","jun","jul","ago","sep","oct","nov","dic"];
const dlab=d=>{const p=d.split("-");return +p[2]+" "+(LANG==="fr"?MONF:LANG==="es"?MONS:MON)[+p[1]-1]+" "+p[0]};
const cv=$("m-map"),ctx=cv.getContext("2d");let MW=0,MH=0,proj,bg,mapReady=false;
function setupMap(){if(!window.d3||!window.topojson)return;const box=cv.parentNode,dpr=Math.min(window.devicePixelRatio||1,2);MW=Math.max(200,box.clientWidth);MH=Math.max(100,box.clientHeight);if(!MW||!MH)return;cv.width=MW*dpr;cv.height=MH*dpr;
proj=d3.geoEqualEarth().fitExtent([[4,4],[MW-4,MH-4]],{type:"Sphere"});bg=document.createElement("canvas");bg.width=cv.width;bg.height=cv.height;const b=bg.getContext("2d");b.scale(dpr,dpr);const path=d3.geoPath(proj,b);
try{const world=JSON.parse($("world").textContent);b.beginPath();path(topojson.feature(world,world.objects.land));b.fillStyle="#1a2a3d";b.fill();b.lineWidth=.6;b.strokeStyle="#243b55";b.stroke()}catch(err){}
ctx.setTransform(dpr,0,0,dpr,0,0);MEV.forEach(e=>{e.xy=e.ll?proj(e.ll):null});mapReady=true}
let cursor=0,tR=N,kgSum=0;const items=new Map(),ctry=new Map();
function resetState(){cursor=0;kgSum=0;items.clear();ctry.clear()}
function advance(t){if(cursor>0&&MEV[cursor-1].t>t)resetState();while(cursor<MEV.length&&MEV[cursor].t<=t){const e=MEV[cursor++];kgSum+=e.kg||0;items.set(e.it,(items.get(e.it)||0)+1);if(e.c)ctry.set(e.c,(ctry.get(e.c)||0)+1)}}
function drawMap(t){if(!mapReady)return;ctx.save();ctx.setTransform(1,0,0,1,0,0);ctx.clearRect(0,0,cv.width,cv.height);ctx.drawImage(bg,0,0);ctx.restore();
ctx.fillStyle="#7fb4ff";ctx.globalAlpha=.7;ctx.beginPath();for(let i=0;i<cursor;i++){const p=MEV[i].xy;if(p&&t-MEV[i].t>.5){ctx.moveTo(p[0]+2.6,p[1]);ctx.arc(p[0],p[1],2.6,0,6.283)}}ctx.fill();ctx.globalAlpha=1;
for(let i=cursor-1;i>=0;i--){const e=MEV[i],age=t-e.t;if(age>.5)break;const p=e.xy;if(!p)continue;const k=age/.5;ctx.beginPath();ctx.arc(p[0],p[1],2+14*k,0,6.283);ctx.strokeStyle="#ff8a3d";ctx.globalAlpha=(1-k)*.9;ctx.lineWidth=1.5;ctx.stroke();ctx.beginPath();ctx.arc(p[0],p[1],2.6,0,6.283);ctx.fillStyle="#ff8a3d";ctx.globalAlpha=1-k*.4;ctx.fill()}ctx.globalAlpha=1}
const RH=30,TOP=6;const races={c:{host:$("race-c"),els:new Map()},k:{host:$("race-k"),els:new Map()}};
function clearRaces(){Object.values(races).forEach(R=>{R.host.innerHTML="";R.els.clear()})}
function race(R,map){const top=[...map.entries()].sort((a,b)=>b[1]-a[1]||(a[0]<b[0]?-1:1)).slice(0,TOP),max=top.length?top[0][1]:1,keep=new Set(top.map(x=>x[0]));
top.forEach(([k,v],i)=>{let el=R.els.get(k);if(!el){el=document.createElement("div");el.className="row";el.innerHTML='<span class="l"></span><span class="t"><span class="b"></span><span class="n"></span></span>';el.querySelector(".l").textContent=tr(k);el.style.transform="translateY("+TOP*RH+"px)";el.style.opacity=0;R.host.appendChild(el);R.els.set(k,el);el._b=el.querySelector(".b");el._n=el.querySelector(".n");void el.offsetWidth}
el.style.opacity=1;el.style.transform="translateY("+(i*RH+2)+"px)";const w=78*v/max;el._b.style.width=w+"%";el._n.style.left=w+"%";el._n.textContent=fmt(v)});
R.els.forEach((el,k)=>{if(!keep.has(k)){el.style.opacity=0;el.style.transform="translateY("+TOP*RH+"px)"}})}
function drawCols(t){const di=Math.min(N-1,Math.floor(t));for(let i=0;i<N;i++){let h=0;if(i<di)h=perDay[i];else if(i===di)h=perDay[i]*(t-di);mb[i].style.height=(92*h/maxDay)+"%";mb[i].className=i===di&&t<N?"now":(i<di||t>=N?"on":"")}}
let lastSlow=-1,playing=false,raf=0,last=0,speed=1;const speeds=[0.5,1,2,4];
function frame(t){t=Math.max(0,Math.min(N,t));tR=t;advance(t);const di=Math.min(N-1,Math.floor(t));
$("m-date").textContent=dlab(DAYS[di]);$("m-day").textContent=W("Day ","Jour ","Día ")+(di+1)+W(" of "," sur "," de ")+N;
$("m-k1").textContent=fmt(cursor);$("m-k3").textContent=fmt(ctry.size);$("m-k2").textContent=fmt(Math.round(kgSum/1000));
drawMap(t);drawCols(t);const now=performance.now();if(now-lastSlow>120||!playing){race(races.c,items);race(races.k,ctry);lastSlow=now}$("m-scrub").value=Math.round(t/N*3000)}
function tick(ts){if(!playing)return;const dt=Math.min(.1,(ts-last)/1000);last=ts;const t=tR+dt*(N/36)*speed;frame(t);if(t>=N){pause();return}raf=requestAnimationFrame(tick)}
function play(){if(tR>=N){tR=0;clearRaces()}playing=true;$("m-play").textContent=W("Pause","Pause","Pausa");last=performance.now();cancelAnimationFrame(raf);raf=requestAnimationFrame(tick)}
function pause(){playing=false;cancelAnimationFrame(raf);$("m-play").textContent=tR>=N?T("b_play"):W("Resume","Reprendre","Continuar")}
$("m-play").addEventListener("click",()=>playing?pause():play());$("m-replay").addEventListener("click",()=>{tR=0;clearRaces();frame(0);play()});
$("m-speed").addEventListener("click",()=>{speed=speeds[(speeds.indexOf(speed)+1)%speeds.length];$("m-speed").textContent=speed+"×"});
$("m-scrub").addEventListener("input",e=>{pause();clearRaces();frame(+e.target.value/3000*N)});
$("m-ax0").textContent=dlab(DAYS[0]).replace(/ \d{4}$/,"");$("m-ax1").textContent=dlab(DAYS[N-1]).replace(/ \d{4}$/,"");
let motionStarted=false;
function motionEnter(){if(!mapReady)setupMap();if(motionScope!==$("f-scope").value||!MEV.length){buildMotion();motionStarted=false}$("m-ax0").textContent=dlab(DAYS[0]).replace(/ \d{4}$/,"");$("m-ax1").textContent=dlab(DAYS[N-1]).replace(/ \d{4}$/,"");if(!motionStarted){motionStarted=true;tR=N;frame(N);$("m-play").textContent=T("b_play");setTimeout(()=>{if(tR>=N){tR=0;clearRaces();frame(0);play()}},600)}else frame(tR)}
window.addEventListener("resize",()=>{if(page==="motion"){mapReady=false;setupMap();frame(tR)}});
/* ask */
const SUGG=[["How many e-commerce cases in France?","Combien de cas e-commerce en France ?"],["Top commodities in the last 30 days","Principales marchandises des 30 derniers jours"],["Which countries report the most drug seizures?","Quels pays publient le plus de saisies de drogues ?"],["What share of cases comes from official sources?","Quelle part des cas vient de sources officielles ?"],["Latest tobacco cases","Derniers cas de tabac"]];
function sugg(){$("sugg").innerHTML=SUGG.map(s=>'<button type="button">'+esc(W(s[0],s[1]))+'</button>').join("");$("sugg").querySelectorAll("button").forEach(b=>b.addEventListener("click",()=>{$("askq").value=b.textContent;ask()}))}
const norm=s=>s.toLowerCase().normalize("NFD").replace(/[̀-ͯ]/g,"");
function answer(q){const n=norm(q);let rows=ALL.slice();const parts=[];
if(/30 (days|jours|derniers)|last month|dernier mois/.test(n)){rows=rows.filter(e=>e.d>=DAYS[0]);parts.push(W("last 30 days","30 derniers jours"))}
if(/e-?commerce|colis|parcel|postal/.test(n)){rows=rows.filter(e=>(e.es||0)>=1);parts.push("e-commerce")}
const coms=cnt(ALL,e=>e.co).map(x=>x[0]);const w1=c=>{const w=norm(c).split(" ")[0];return w.length>3&&n.includes(w)};const hit=coms.find(c=>w1(c)||(COM_FR[c]&&w1(COM_FR[c])))||( /drug|drogue/.test(n)?"Drugs":/tobacco|tabac|cigarette/.test(n)?"Tobacco":/counterfeit|contrefa|ipr|dpi/.test(n)?"IPR":null);
if(hit){rows=rows.filter(e=>e.co===hit);parts.push(cl(hit))}
const ctrs=cnt(ALL,e=>e.c).map(x=>x[0]);const FRC={"france":"France","espagne":"Spain","allemagne":"Germany","belgique":"Belgium","italie":"Italy","royaume-uni":"United Kingdom","etats-unis":"United States","irlande":"Ireland","pays-bas":"Netherlands"};
let ct=ctrs.find(c=>n.includes(norm(c))||(LBL[c]&&LBL[c].some(x=>x&&n.includes(norm(x)))));if(!ct){const k=Object.keys(FRC).find(k=>n.includes(k));if(k)ct=FRC[k]}
if(ct){rows=rows.filter(e=>e.c===ct);parts.push(ct)}
const scope=parts.length?" ("+parts.join(", ")+")":"";
if(/official|officiel/.test(n)){const off=rows.filter(e=>["customs","police","prosecution","government_other"].includes(e.st)).length;return W(`${fmt(off)} of ${fmt(rows.length)} cases${scope} come from an official source (customs, police or prosecution), that is ${rows.length?Math.round(100*off/rows.length):0} %.`,`${fmt(off)} cas sur ${fmt(rows.length)}${scope} proviennent d'une source officielle (douane, police ou parquet), soit ${rows.length?Math.round(100*off/rows.length):0} %.`)}
if(/latest|last cases|derniers cas|recent/.test(n)){const r=rows.slice(0,5);return W(`The ${r.length} most recent cases${scope}:`,`Les ${r.length} cas les plus récents${scope} :`)+"<table>"+r.map(e=>`<tr><td>${dfull(e.d)}</td><td>${esc(tr(e.c)||"")}</td><td>${esc(cl(e.co))}</td><td><a href="${esc(e.url||"#")}" target="_blank" rel="noopener">${esc(e.src||"link")}</a></td></tr>`).join("")+"</table>"}
if(/which countr|quels pays|where|ou /.test(n)||(/top|principal|most|plus/.test(n)&&/countr|pays/.test(n))){const t=cnt(rows,e=>e.c).slice(0,8);return W(`Countries with the most published cases${scope}:`,`Pays avec le plus de cas publiés${scope} :`,`Países con más casos publicados${scope}:`)+"<table>"+t.map(x=>`<tr><td>${esc(tr(x[0]))}</td><td>${fmt(x[1])}</td></tr>`).join("")+"</table>"}
if(/top|principal|most|plus|which commod|quelles marchandises|what is seized|ce qui est saisi/.test(n)){const t=cnt(rows,e=>e.co).slice(0,8);return W(`Main commodities${scope}:`,`Principales marchandises${scope} :`)+"<table>"+t.map(x=>`<tr><td>${esc(cl(x[0]))}</td><td>${fmt(x[1])}</td></tr>`).join("")+"</table>"}
const e=rows.filter(x=>(x.es||0)>=1).length;return W(`${fmt(rows.length)} published cases${scope}, of which ${fmt(e)} flagged e-commerce (${rows.length?Math.round(100*e/rows.length):0} %), in ${fmt(new Set(rows.map(x=>x.c).filter(Boolean)).size)} countries. Data to ${dfull(ASOF)}.`,`${fmt(rows.length)} cas publiés${scope}, dont ${fmt(e)} marqués e-commerce (${rows.length?Math.round(100*e/rows.length):0} %), dans ${fmt(new Set(rows.map(x=>x.c).filter(Boolean)).size)} pays. Données au ${dfull(ASOF)}.`)}
function ask(){const q=$("askq").value.trim();if(!q)return;const m=$("msgs");m.insertAdjacentHTML("beforeend",'<div class="msg q">'+esc(q)+'</div>');m.insertAdjacentHTML("beforeend",'<div class="msg a">'+answer(q)+'</div>');m.scrollTop=m.scrollHeight;$("askq").value=""}
$("askf").addEventListener("submit",e=>{e.preventDefault();ask()});
/* export : CSV lisible par Excel (séparateur ; déclaré, BOM UTF-8) */
function csv(name,head,rows){const esc2=v=>'"'+String(v==null?"":v).replace(/"/g,'""')+'"';const body="sep=;\n"+head.map(esc2).join(";")+"\n"+rows.map(r=>r.map(esc2).join(";")).join("\n");
const a=document.createElement("a");a.href=URL.createObjectURL(new Blob(["\ufeff"+body],{type:"text/csv;charset=utf-8"}));a.download=name;a.click();setTimeout(()=>URL.revokeObjectURL(a.href),1000)}
function exportCases(){let v=view();if(page==="ecom")v=v.filter(e=>(e.es||0)>=+$("f-min").value);
csv("seizure_watch_cases_"+ASOF+".csv",["Date","Country of seizure","Commodity","Detail","Product","Conveyance","Concealment","Quantity (kg)","Origin","Destination","E-commerce score","Signals","Source","Source type","Headline","Link"],
v.map(e=>[e.d,e.c,e.co,e.c1,e.c3,e.cv,e.cc,e.q,e.o,e.de,e.es||0,(e.er||[]).join(", "),e.src,e.st,e.mo,e.url]))}
function exportNews(){const ty=$("n-type").value,na=$("n-nat").value,la=$("n-lang").value,toks=qtoks();const rows=(NEWS.news||[]).filter(a=>(!ty||a.k===ty)&&(!na||a.nat===na)&&(!la||a.lang===la)&&hit(toks,[a.t,a.sm,a.s]));
csv("seizure_watch_news_"+ASOF+".csv",["Date","Type","Source","Source type","Language","E-commerce score","Signals","Repeats","Title","Summary","Link"],rows.map(a=>[a.d,a.k,a.s,a.nat,a.lang,a.es||0,(a.er||[]).join(", "),a.n,a.t,a.sm,a.u]))}
$("f-export").addEventListener("click",exportCases);$("n-export").addEventListener("click",exportNews);
/* état partageable dans l'adresse : page, langue, filtres, recherche */
const STATE=[["page",()=>page],["lang",()=>LANG],["per",()=>$("f-per").value],["scope",()=>$("f-scope").value],["com",()=>$("f-com").value],["ctry",()=>$("f-ctry").value],["min",()=>$("f-min").value],["ntype",()=>$("n-type").value],["nnat",()=>$("n-nat").value],["nlang",()=>$("n-lang").value],["q",()=>$("q").value.trim()]];
const DEFAULTS={page:"watch2",lang:"en",per:"0",scope:"all",com:"",ctry:"",min:"1",ntype:"",nnat:"",nlang:"",q:""};
function writeState(){const u=new URLSearchParams();STATE.forEach(([k,f])=>{const v=f();if(v!==DEFAULTS[k]&&v!=="")u.set(k,v)});const qs=u.toString();history.replaceState(null,"",location.pathname+(qs?"?"+qs:""))}
function readState(){const u=new URLSearchParams(location.search);const g=k=>u.get(k)??DEFAULTS[k];
if(["en","fr","es"].includes(g("lang")))LANG=g("lang");$("f-per").value=g("per");$("f-scope").value=g("scope");$("f-min").value=g("min");$("n-type").value=g("ntype");$("n-nat").value=g("nnat");$("n-lang").value=g("nlang");$("q").value=g("q");
return {page:g("page"),com:g("com"),ctry:g("ctry")}}
/* nav & render */
let page="watch2";
const CHAN=[["amazon","Amazon"],["ebay","eBay"],["temu","Temu"],["shein","Shein"],["aliexpress","AliExpress"],["alibaba","Alibaba"],["taobao","Taobao"],["etsy","Etsy"],["vinted","Vinted"],["mercado","Mercado Libre"],["lazada","Lazada"],["shopee","Shopee"],["flipkart","Flipkart"],["jumia","Jumia"],["ozon","Ozon"],["wildberries","Wildberries"],["allegro","Allegro"],["telegram","Telegram"],["whatsapp","WhatsApp"],["instagram","Instagram"],["snapchat","Snapchat"],["tiktok","TikTok"],["facebook","Facebook"],["dark ?web|darknet|dark ?net","Dark web"],["marketplace|market ?place","Marketplace"],["online (shop|store|platform|seller|vendor|retailer|pharmacy)|e-?shop|webshop|boutique en ligne|tienda (en línea|online)","Online shop"]].map(([r,n])=>[new RegExp("\\b("+r+")\\b","i"),n]);
function ecom(){const min=+$("f-min").value,all=view(),v=all.filter(e=>(e.es||0)>=min);
$("e-k1").textContent=fmt(v.length);$("e-k2").textContent=fmt(all.filter(e=>(e.es||0)>=2).length);$("e-k3").textContent=all.length?Math.round(1000*v.length/all.length)/10+(LANG==="en"?"%":" %"):"–";$("e-k4").textContent=fmt(new Set(v.map(e=>e.c).filter(Boolean)).size);
weeks($("e-weeks"),v,"e-ax0","e-ax1");bars($("e-com"),cnt(v,x=>x.co),cl);bars($("e-ctry"),cnt(v,x=>x.c).slice(0,15),tr);
bars($("e-sig"),cnt(v.flatMap(x=>x.er||[]),k=>tr(SIG[k]||k)));bars($("e-conv"),cnt(v,x=>x.cv),tr);
bars($("e-chan"),cnt(v.flatMap(x=>{const t=(x.mo||"")+" "+(x.cc||"");return CHAN.filter(([re])=>re.test(t)).map(([,n])=>n)}),k=>k).slice(0,12));
feed(v,"e-feed",40)}
$("f-min").addEventListener("change",()=>{if(page==="ecom")ecom()});
$("e-motion").addEventListener("click",()=>{$("f-scope").value="p";document.querySelector('.nav>button[data-p="motion"]').click()});
const NEWS=JSON.parse($("news").textContent);const NTYPE={Operation:["Operation","Opération","Operación"],Regulation:["Regulation","Réglementation","Regulación"],Report:["Report","Rapport","Informe"],Seizure:["Seizure","Saisie","Incautación"],Trend:["Trend","Tendance","Tendencia"]};
const ntyp=k=>{const a=NTYPE[k]||[k,k,k];return LANG==="fr"?a[1]:LANG==="es"?a[2]:a[0]};
const ncard=a=>'<div class="ncard"><div class="h"><a class="t" href="'+esc(a.u||"#")+'" target="_blank" rel="noopener noreferrer">'+esc(a.t)+'</a></div><div class="h"><span class="chip k">'+esc(ntyp(a.k))+'</span>'+(a.nat==="official"?'<span class="chip off">'+W("official source","source officielle","fuente oficial")+'</span>':a.nat==="international"?'<span class="chip int">'+W("international organisation","organisation internationale","organización internacional")+'</span>':"")+(a.lang?'<span class="chip n">'+a.lang.toUpperCase()+'</span>':"")+((a.es||0)>=2?'<span class="chip e">e-commerce · '+a.es+'/3</span>':"")+'<span class="m">'+(a.d?dfull(a.d):"")+(a.s?' · '+esc(a.s):"")+(a.n>1?' · '+a.n+' '+W("reports","reprises","repeticiones"):"")+'</span></div>'+(a.sm?'<div class="m">'+esc(a.sm)+'</div>':"")+(a.note?'<div class="m">'+esc(a.note)+'</div>':"")+'</div>';
function watch2(){const ty=$("n-type").value,na=$("n-nat").value,la=$("n-lang").value;
const cur=NEWS.curated||[];$("n-curated-tile").style.display=cur.length?"":"none";$("n-curated").innerHTML=cur.map(c=>ncard({t:c.title,u:c.url,d:c.date,k:c.type||"Trend",note:c.note,s:c.source})).join("");
const toks=qtoks();const rows=(NEWS.news||[]).filter(a=>(!ty||a.k===ty)&&(!na||a.nat===na)&&(!la||a.lang===la)&&hit(toks,[a.t,a.sm,a.s,ntyp(a.k)]));
$("n-count").textContent=(NEWS.news||[]).length?fmt(rows.length)+" "+W("articles in the last 30 days","articles sur les 30 derniers jours","artículos en los últimos 30 días")+(rows.length?"":" · "+W("no result for these filters","aucun résultat pour ces filtres","sin resultados para estos filtros")):W("No article collected yet: the first nightly run fills this page.","Aucun article collecté pour l'instant : le premier passage nocturne remplit cette page.","Aún no hay artículos: la primera ejecución nocturna llena esta página.");
$("n-feed").innerHTML=rows.slice(0,80).map(ncard).join("");
feed(ALL.filter(e=>(e.es||0)>=1&&caseHit(e,toks)),"n-cases",8)}
["n-type","n-nat","n-lang"].forEach(i=>$(i).addEventListener("change",()=>{if(page==="watch2")watch2()}));
$("n-more").addEventListener("click",()=>document.querySelector('.nav>button[data-p="ecom"]').click());
const SRCD=JSON.parse($("src").textContent);let SRCTAB="off";
const SRCLANG={en:"English",fr:"French",es:"Spanish",pt:"Portuguese",ar:"Arabic",tr:"Turkish",ru:"Russian",zh:"Chinese",hi:"Hindi",vi:"Vietnamese",nl:"Dutch",de:"German",da:"Danish",et:"Estonian",am:"Amharic",is:"Icelandic",mn:"Mongolian",no:"Norwegian",sk:"Slovak",sv:"Swedish",it:"Italian",ja:"Japanese",ko:"Korean",id:"Indonesian",th:"Thai",ur:"Urdu",fa:"Persian",pl:"Polish",uk:"Ukrainian",ro:"Romanian",el:"Greek",he:"Hebrew",ms:"Malay",bn:"Bengali",sw:"Swahili"};
const SRCLANGFR={English:"Anglais",French:"Français",Spanish:"Espagnol",Portuguese:"Portugais",Arabic:"Arabe",Turkish:"Turc",Russian:"Russe",Chinese:"Chinois",Hindi:"Hindi",Vietnamese:"Vietnamien",Dutch:"Néerlandais",German:"Allemand",Danish:"Danois",Estonian:"Estonien",Amharic:"Amharique",Icelandic:"Islandais",Mongolian:"Mongol",Norwegian:"Norvégien",Slovak:"Slovaque",Swedish:"Suédois",Italian:"Italien",Japanese:"Japonais",Korean:"Coréen",Indonesian:"Indonésien",Thai:"Thaï",Urdu:"Ourdou",Persian:"Persan",Polish:"Polonais",Ukrainian:"Ukrainien",Romanian:"Roumain",Greek:"Grec",Hebrew:"Hébreu",Malay:"Malais",Bengali:"Bengali",Swahili:"Swahili"};
const SRCLANGES={English:"Inglés",French:"Francés",Spanish:"Español",Portuguese:"Portugués",Arabic:"Árabe",Turkish:"Turco",Russian:"Ruso",Chinese:"Chino",Hindi:"Hindi",Vietnamese:"Vietnamita",Dutch:"Neerlandés",German:"Alemán",Danish:"Danés",Estonian:"Estonio",Amharic:"Amárico",Icelandic:"Islandés",Mongolian:"Mongol",Norwegian:"Noruego",Slovak:"Eslovaco",Swedish:"Sueco",Italian:"Italiano",Japanese:"Japonés",Korean:"Coreano",Indonesian:"Indonesio",Thai:"Tailandés",Urdu:"Urdu",Persian:"Persa",Polish:"Polaco",Ukrainian:"Ucraniano",Romanian:"Rumano",Greek:"Griego",Hebrew:"Hebreo",Malay:"Malayo",Bengali:"Bengalí",Swahili:"Suajili"};
function srcLang(c){const e=SRCLANG[c]||c;return LANG==="fr"?(SRCLANGFR[e]||e):LANG==="es"?(SRCLANGES[e]||e):e}
const SRCTYPE=()=>({customs:W("Customs","Douane","Aduana"),police:W("Police","Police","Policía"),border:W("Border agency","Agence frontalière","Agencia fronteriza"),narcotics:W("Drug enforcement","Lutte antidrogue","Antinarcóticos"),navy_coastguard:W("Navy / coast guard","Marine / garde-côtes","Marina / guardacostas"),prosecution:W("Prosecution / justice","Parquet / justice","Fiscalía / justicia"),government_other:W("Other government body","Autre organisme public","Otro organismo público"),international_organisation:W("International organisation","Organisation internationale","Organización internacional"),think_tank:W("Think tank / NGO","Think tank / ONG","Think tank / ONG")});
function srcCat(c){return c.startsWith("Tier 1")?W("Official","Officielle","Oficial"):c.startsWith("Tier 2")?W("International / institutional","Internationale / institutionnelle","Internacional / institucional"):W("Media","Média","Medios")}
function sources(){
  const q=fold($("q").value.trim()), toks=q?q.split(/\s+/):[];
  const hit=cells=>!toks.length||toks.every(t=>fold(cells.join(" ")).includes(t));
  const off=SRCD.off, ctry=new Set(off.map(r=>r[1]).filter(c=>c&&c!=="International"));
  const langs=new Set([...SRCD.edi.map(r=>r[0]),...SRCD.qry.map(r=>r[0])].filter(Boolean));
  $("s-k1").textContent=off.length.toLocaleString(LANG);$("s-k2").textContent=ctry.size.toLocaleString(LANG);$("s-k3").textContent=SRCD.med.length.toLocaleString(LANG);$("s-k4").textContent=langs.size.toLocaleString(LANG);
  document.querySelectorAll("#src-tabs button").forEach(b=>b.classList.toggle("on",b.dataset.t===SRCTAB));
  let head=[],rows=[];
  if(SRCTAB==="off"){head=[W("Organisation","Organisation","Organización"),W("Country","Pays","País"),W("Type","Type","Tipo"),W("Category","Catégorie","Categoría"),W("Language","Langue","Idioma"),W("Method","Méthode","Método"),W("Cases","Cas","Casos")];
    const ST=SRCTYPE();rows=off.map(r=>[r[0],tr(r[1])||r[1],ST[r[2]]||r[2],srcCat(r[3]),srcLang(r[6]),r[7],r[8],r[5]]).filter(r=>hit(r.slice(0,6))).sort((a,b)=>b[6]-a[6]||a[1].localeCompare(b[1])||a[0].localeCompare(b[0]));}
  else if(SRCTAB==="med"){head=[W("Outlet","Média","Medio"),W("Main language","Langue principale","Idioma principal"),W("Main seizure country","Pays de saisie principal","País principal de incautación"),W("Cases","Cas","Casos"),W("Last case","Dernier cas","Último caso")];
    rows=SRCD.med.map(r=>[r[0],srcLang(r[1]),tr(r[2])||r[2],r[3],r[4],/^[a-z0-9.-]+\.[a-z]{2,}$/i.test(r[0])?"https://"+r[0]+"/":""]).filter(r=>hit(r.slice(0,3))).sort((a,b)=>b[3]-a[3]);}
  else if(SRCTAB==="qry"){head=[W("Language","Langue","Idioma"),W("Query","Requête","Consulta"),W("Channel","Canal","Canal")];
    rows=SRCD.qry.map(r=>[srcLang(r[0]),r[1],r[2]]).filter(hit).sort((a,b)=>a[0].localeCompare(b[0])||a[2].localeCompare(b[2]));}
  else {head=[W("Language","Langue","Idioma"),W("Country edition","Édition pays","Edición país"),W("Google News code","Code Google News","Código Google News")];
    rows=SRCD.edi.map(r=>[srcLang(r[0]),r[1],r[2]]).filter(hit).sort((a,b)=>a[0].localeCompare(b[0]));}
  const link=(txt,url)=>url?'<a href="'+esc(url)+'" target="_blank" rel="noopener">'+esc(txt)+'</a>':esc(txt);
  const nCols=head.length;
  $("src-tbl").innerHTML="<thead><tr>"+head.map(h=>"<th>"+esc(h)+"</th>").join("")+"</tr></thead><tbody>"+rows.map(r=>"<tr>"+r.slice(0,nCols).map((c,i)=>{const num=typeof c==="number";return '<td class="'+(num?"n":"")+'">'+(i===0&&r[nCols]?link(c,r[nCols]):num?c.toLocaleString(LANG):esc(c))+"</td>"}).join("")+"</tr>").join("")+"</tbody>";
  $("src-dl").onclick=()=>csv("seizure_watch_sources_"+SRCTAB+"_"+new Date().toISOString().slice(0,10)+".csv",head.concat(r=>[]).slice(0,nCols).concat(SRCTAB==="off"||SRCTAB==="med"?["URL"]:[]),rows.map(r=>r.slice(0,nCols).concat(r[nCols]?[r[nCols]]:[])));
}
document.querySelectorAll("#src-tabs button").forEach(b=>b.addEventListener("click",()=>{SRCTAB=b.dataset.t;sources()}));
function help(){document.querySelectorAll("[data-help]").forEach(d=>d.hidden=d.dataset.help!==LANG)}
// Compteur : une vue par couple page/langue, seulement quand l'un des deux change (pas à chaque filtre)
let LASTHIT="";function gcHit(){const path="/"+page+"/"+LANG;if(path===LASTHIT)return;LASTHIT=path;if(window.goatcounter&&goatcounter.count)goatcounter.count({path:path,title:document.title,event:false})}
function render(){writeState();const v=view();gcHit();if(page==="help")help();else if(page==="sources")sources();else if(page==="watch2")watch2();else if(page==="ecom")ecom();else if(page==="overview")overview(v);else if(page==="watch")feed(v);else if(page==="motion")motionEnter();}
document.querySelectorAll(".nav>button").forEach(b=>b.addEventListener("click",()=>{page=b.dataset.p;document.querySelectorAll(".nav>button").forEach(x=>x.toggleAttribute("aria-current",false));b.setAttribute("aria-current","page");document.querySelectorAll(".page").forEach(s=>s.hidden=s.id!=="p-"+page);$("filters").style.display=page==="overview"||page==="watch"||page==="ecom"?"":"none";$("f-scope").closest("label").style.display=page==="ecom"?"none":"";render();window.scrollTo({top:0})}));
["f-per","f-scope","f-com","f-ctry"].forEach(i=>$(i).addEventListener("change",render));
$("q").addEventListener("input",()=>{clearTimeout(window.__q);window.__q=setTimeout(render,250)});$("qform").addEventListener("submit",e=>{e.preventDefault();render()});$("q-clear").addEventListener("click",()=>{$("q").value="";render()});
$("f-reset").addEventListener("click",()=>{$("q").value="";$("f-per").value="0";$("f-scope").value="all";$("f-com").value="";$("f-ctry").value="";if($("f-min"))$("f-min").value="1";render()});
$("n-reset").addEventListener("click",()=>{["n-type","n-nat","n-lang"].forEach(i=>$(i).value="");render()});
document.querySelectorAll(".lang button").forEach(b=>b.addEventListener("click",()=>{LANG=b.dataset.l;i18n();setup();sugg();clearRaces();if(MEV.length)buildMotion();render()}));
const st=readState();i18n();setup();sugg();$("f-com").value=st.com;$("f-ctry").value=st.ctry;const nb=document.querySelector('.nav>button[data-p="'+st.page+'"]');if(nb&&st.page!=="watch2")nb.click();else{document.querySelectorAll(".page").forEach(x=>x.hidden=x.id!=="p-watch2");$("filters").style.display="none";render()}
})();
</script>
<!-- Visit counter (GoatCounter): no cookie, no IP stored; counts page, language and country only. Skipped on file:// previews. -->
<script>if(location.protocol!=="file:"){var g=document.createElement("script");g.async=true;g.src="https://gc.zgo.at/count.js";g.setAttribute("data-goatcounter","https://wcoseizurewatch.goatcounter.com/count");g.setAttribute("data-goatcounter-settings",JSON.stringify({no_onload:true}));g.onload=function(){LASTHIT="";gcHit()};document.body.appendChild(g)}</script>
</body>
</html>'''
world = pathlib.Path(str(pathlib.Path(__file__).resolve().parents[1]/'site'/'data'/'land-110m.json')).read_text()
geo = pathlib.Path(str(pathlib.Path(__file__).resolve().parents[1]/'site'/'data'/'geo.json')).read_text()
pathlib.Path(OUT).write_text(html.replace('__DATA__', data.replace('</', '<\\/')).replace('__SRC__', src_json.replace('</', '<\\/')).replace('__WORLD__', world).replace('__LBL__', lbl_json.replace('</', '<\\/')).replace('__NEWS__', news_json.replace('</', '<\\/')).replace('__GEO__', geo))
print('ok')
