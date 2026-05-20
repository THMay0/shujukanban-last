import json
import re
from datetime import datetime, timedelta
from pathlib import Path
from zipfile import ZipFile
import xml.etree.ElementTree as ET

BASE_DIR = Path(__file__).resolve().parent
ANCHOR_XLSX = BASE_DIR / "【快手】直播数据整理.xlsx"
PLATFORM_XLSX = BASE_DIR / "【直播大盘数据】总表（ai训练版）.xlsx"
OUTPUT_HTML = BASE_DIR / "暗区突围快手直播数据看板.html"

NS = {
    "a": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}
PKG_NS = "http://schemas.openxmlformats.org/package/2006/relationships"


def excel_date(value):
    if value is None or value == "":
        return ""
    s = str(value).strip()
    if re.fullmatch(r"\d{8}", s):
        return f"{s[:4]}/{int(s[4:6])}/{int(s[6:8])}"
    try:
        n = float(s)
    except ValueError:
        return s
    if 30000 <= n <= 60000:
        dt = datetime(1899, 12, 30) + timedelta(days=int(n))
        return f"{dt.year}/{dt.month}/{dt.day}"
    return s


def date_key(d):
    y, m, day = [int(x) for x in d.split("/")]
    return y, m, day


def to_num(value):
    if value is None:
        return None
    s = str(value).strip().replace(",", "").replace("，", "")
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


class XlsxReader:
    def __init__(self, path):
        self.path = path
        self.z = ZipFile(path)
        self.shared = self._load_shared_strings()
        self.sheet_paths = self._load_sheet_paths()

    def close(self):
        self.z.close()

    def _load_shared_strings(self):
        if "xl/sharedStrings.xml" not in self.z.namelist():
            return []
        root = ET.fromstring(self.z.read("xl/sharedStrings.xml"))
        strings = []
        for si in root.findall("a:si", NS):
            strings.append("".join(t.text or "" for t in si.findall(".//a:t", NS)))
        return strings

    def _load_sheet_paths(self):
        workbook = ET.fromstring(self.z.read("xl/workbook.xml"))
        rels_root = ET.fromstring(self.z.read("xl/_rels/workbook.xml.rels"))
        rels = {r.attrib["Id"]: r.attrib["Target"] for r in rels_root.findall(f"{{{PKG_NS}}}Relationship")}
        result = {}
        for sheet in workbook.find("a:sheets", NS):
            name = sheet.attrib["name"]
            rid = sheet.attrib[f"{{{NS['r']}}}id"]
            target = rels[rid]
            path = "xl/" + target.lstrip("/") if not target.startswith("xl/") else target
            result[name] = path
        return result

    @staticmethod
    def _col_index(ref):
        letters = "".join(ch for ch in ref if ch.isalpha())
        n = 0
        for ch in letters:
            n = n * 26 + ord(ch.upper()) - 64
        return n - 1

    def _cell_value(self, cell):
        t = cell.attrib.get("t")
        if t == "s":
            v = cell.find("a:v", NS)
            return self.shared[int(v.text)] if v is not None and v.text else ""
        if t == "inlineStr":
            return "".join(x.text or "" for x in cell.findall(".//a:t", NS))
        v = cell.find("a:v", NS)
        return v.text if v is not None and v.text is not None else ""

    def rows(self, sheet_name):
        if sheet_name not in self.sheet_paths:
            return []
        root = ET.fromstring(self.z.read(self.sheet_paths[sheet_name]))
        out = []
        for row in root.findall(".//a:sheetData/a:row", NS):
            values = []
            for cell in row.findall("a:c", NS):
                idx = self._col_index(cell.attrib.get("r", "A1"))
                while len(values) <= idx:
                    values.append("")
                values[idx] = self._cell_value(cell)
            out.append(values)
        return out


def parse_anchor_list(reader):
    rows = reader.rows("主播名单")
    names = []
    id_to_name = {}
    for row in rows[1:]:
        if len(row) < 2:
            continue
        name = str(row[0]).strip()
        uid = str(row[1]).strip()
        if name and uid:
            if name not in names:
                names.append(name)
            id_to_name[uid] = name
    return names, id_to_name


def parse_metric_sheet(reader, sheet_name, id_to_name):
    rows = reader.rows(sheet_name)
    if len(rows) < 3:
        return {}
    header = rows[1]
    date_cols = {}
    for idx, cell in enumerate(header):
        d = excel_date(cell)
        if re.fullmatch(r"\d{4}/\d{1,2}/\d{1,2}", d):
            date_cols[idx] = d
    data = {}
    for row in rows[2:]:
        if len(row) < 2:
            continue
        raw_name = str(row[0]).strip()
        uid = str(row[1]).strip()
        name = id_to_name.get(uid, raw_name)
        if not name:
            continue
        bucket = data.setdefault(name, {})
        for idx, d in date_cols.items():
            if idx >= len(row):
                continue
            v = to_num(row[idx])
            if v is None:
                continue
            bucket[d] = bucket.get(d, 0) + v
    return data


def merge_metrics(*parts):
    merged = {}
    for part in parts:
        for name, values in part.items():
            dst = merged.setdefault(name, {})
            for d, v in values.items():
                dst[d] = dst.get(d, 0) + v
    return merged


def parse_platform(reader):
    rows = reader.rows("快手大盘情况")
    if not rows:
        return {}
    header = [str(x).strip() for x in rows[0]]
    date_idx = header.index("日期") if "日期" in header else 1
    value_idx = header.index("观看人数")
    data = {}
    for row in rows[1:]:
        if len(row) <= max(date_idx, value_idx):
            continue
        d = excel_date(row[date_idx])
        v = to_num(row[value_idx])
        if re.fullmatch(r"\d{4}/\d{1,2}/\d{1,2}", d) and v is not None:
            data[d] = v
    return data


anchor_reader = XlsxReader(ANCHOR_XLSX)
platform_reader = XlsxReader(PLATFORM_XLSX)
official_anchors, id_to_name = parse_anchor_list(anchor_reader)

ua_data = merge_metrics(
    parse_metric_sheet(anchor_reader, "4月主动看播天数", id_to_name),
    parse_metric_sheet(anchor_reader, "5月近1天UA直播主动心智UA对数", id_to_name),
)
duration_data = merge_metrics(
    parse_metric_sheet(anchor_reader, "4月游戏直播推流时长(分钟)", id_to_name),
    parse_metric_sheet(anchor_reader, "5月游戏直播推流时长（分钟）", id_to_name),
)
play_data = merge_metrics(
    parse_metric_sheet(anchor_reader, "4月游戏直播内容播放用户数", id_to_name),
    parse_metric_sheet(anchor_reader, "5月游戏直播内容用户播放数", id_to_name),
)
platform_watch = parse_platform(platform_reader)
anchor_reader.close()
platform_reader.close()

all_dates = sorted(
    set().union(*(set(x.keys()) for x in ua_data.values()), *(set(x.keys()) for x in duration_data.values()), *(set(x.keys()) for x in play_data.values())),
    key=date_key,
)
platform_dates = sorted(platform_watch.keys(), key=date_key)
all_anchors = sorted(set(ua_data) | set(duration_data) | set(play_data), key=lambda x: official_anchors.index(x) if x in official_anchors else 9999)

default_d2 = all_dates[-1] if all_dates else ""
default_d1 = all_dates[-8] if len(all_dates) >= 8 else (all_dates[0] if all_dates else "")
platform_start = "2026/1/1" if "2026/1/1" in platform_watch else (platform_dates[-180] if len(platform_dates) > 180 else (platform_dates[0] if platform_dates else ""))
platform_end = platform_dates[-1] if platform_dates else ""

payload = {
    "ua": ua_data,
    "duration": duration_data,
    "play": play_data,
    "dates": all_dates,
    "anchors": all_anchors,
    "platform": platform_watch,
    "platformDates": platform_dates,
    "defaultD1": default_d1,
    "defaultD2": default_d2,
    "platformStart": platform_start,
    "platformEnd": platform_end,
}

html = f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width,initial-scale=1.0">
<title>暗区突围快手直播数据看板</title>
<style>
*{{box-sizing:border-box;margin:0;padding:0}}
body{{font-family:"Microsoft YaHei","PingFang SC","Segoe UI",sans-serif;background:#f4f6f9;color:#1f2937}}
.header{{background:#0f172a;color:#fff;padding:30px 40px}}
.header h1{{font-size:28px;font-weight:800;letter-spacing:.3px}}
.header .sub{{font-size:13px;color:#cbd5e1;margin-top:8px}}
.container{{max-width:1600px;margin:0 auto;padding:24px 22px 40px}}
.panel,.card,.table-wrap{{background:#fff;border:1px solid #e6ebf2;border-radius:18px;box-shadow:0 8px 24px rgba(15,23,42,.045);padding:22px;margin-bottom:18px}}
.panel-title,.section-title,.table-wrap h3{{font-size:16px;font-weight:800;color:#111827;margin-bottom:14px}}
.file-zone{{display:flex;gap:14px;align-items:center;flex-wrap:wrap;background:#f8fafc;border:1px dashed #cbd5e1;border-radius:14px;padding:14px 16px}}
.file-zone input[type=file]{{height:auto;padding:0;border:none;background:transparent;font-size:12px}}
.status{{font-size:12px;color:#7b8794}}.status.ok{{color:#047857;font-weight:800}}.status.err{{color:#b91c1c;font-weight:800}}
.row{{display:flex;gap:12px;align-items:center;flex-wrap:wrap;margin-bottom:12px}}
.row:last-child{{margin-bottom:0}}
label{{font-size:13px;font-weight:700;color:#475569}}
select,input{{height:34px;border:1px solid #cbd5e1;border-radius:9px;background:#fff;padding:0 10px;color:#1f2937}}
.btn{{height:34px;border:none;border-radius:9px;padding:0 14px;font-weight:700;cursor:pointer}}
.btn-primary{{background:#0f172a;color:#fff}}.btn-primary:hover{{background:#1e293b}}
.btn-outline{{background:#fff;border:1px solid #cbd5e1;color:#334155}}.btn-outline:hover{{background:#f8fafc}}
.anchor-wrap{{background:#f8fafc;border:1px solid #e2e8f0;border-radius:14px;padding:12px;max-height:170px;overflow:auto;flex:1}}
.anchor-tags{{display:flex;gap:6px;flex-wrap:wrap}}
.anchor-tag{{font-size:12px;padding:6px 10px;border:1px solid #d7dee8;border-radius:999px;background:#fff;color:#334155;cursor:pointer;user-select:none}}
.anchor-tag.selected{{background:#0f172a;color:#fff;border-color:#0f172a}}.anchor-tag.hidden{{display:none}}
.stats{{display:grid;grid-template-columns:repeat(auto-fit,minmax(210px,1fr));gap:16px;margin-bottom:18px}}
.stat{{background:#fff;border:1px solid #e6ebf2;border-radius:18px;padding:18px 20px;box-shadow:0 8px 24px rgba(15,23,42,.045);position:relative;overflow:hidden}}
.stat:before{{content:"";position:absolute;left:0;right:0;top:0;height:3px;background:#0f172a}}
.stat .label{{font-size:12px;color:#7b8794;margin-bottom:7px}}.stat .value{{font-size:25px;font-weight:800;color:#0f172a}}.stat .change{{font-size:12px;margin-top:4px;color:#64748b}}
.grid-2{{display:grid;grid-template-columns:1fr 1fr;gap:18px;margin-bottom:18px}}
.grid-3{{display:grid;grid-template-columns:repeat(3,1fr);gap:18px;margin-bottom:18px}}
.rank-list{{display:grid;gap:8px}}.rank-row{{display:grid;grid-template-columns:34px minmax(80px,1fr) auto;gap:10px;align-items:center;background:#f8fafc;border:1px solid #edf1f6;border-radius:13px;padding:10px 12px}}
.rank-no{{width:26px;height:26px;border-radius:8px;background:#334155;color:#fff;display:grid;place-items:center;font-size:12px;font-weight:800}}.rank-row:nth-child(1) .rank-no,.rank-row:nth-child(2) .rank-no,.rank-row:nth-child(3) .rank-no{{background:#0f172a}}
.rank-name{{font-weight:700;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}}.rank-meta{{font-size:12px;color:#7b8794;margin-top:2px}}.rank-value{{font-weight:800;text-align:right}}
.dash{{display:grid;grid-template-columns:1.1fr .9fr;gap:18px;margin-bottom:18px}}.platform-wide{{margin-bottom:18px}}.chart-box{{background:#fbfcfe;border:1px solid #e6ebf2;border-radius:18px;padding:18px;min-height:300px;position:relative}}
.chart-box canvas{{width:100%;height:250px;display:block}}.platform-wide canvas{{height:420px}}.chart-box.small canvas{{height:210px}}.chart-title{{font-size:14px;font-weight:800;color:#111827;margin-bottom:12px}}
.chart-head{{display:flex;align-items:flex-start;justify-content:space-between;gap:14px;flex-wrap:wrap;margin-bottom:12px}}.chart-head .chart-title{{margin-bottom:0}}.platform-controls{{display:flex;align-items:center;gap:10px;flex-wrap:wrap}}.platform-controls .summary{{font-size:12px;color:#64748b;font-weight:700}}
.tooltip{{position:absolute;display:none;pointer-events:none;background:rgba(15,23,42,.94);color:#fff;border-radius:12px;padding:8px 10px;font-size:12px;line-height:1.55;white-space:nowrap;box-shadow:0 12px 28px rgba(15,23,42,.22)}}
.tabs{{display:flex;gap:6px;background:#edf1f6;border:1px solid #e2e8f0;border-radius:14px;padding:5px;margin-bottom:18px}}
.tab{{flex:1;height:36px;border:none;background:transparent;border-radius:10px;font-weight:800;color:#526174;cursor:pointer}}.tab.active{{background:#0f172a;color:#fff}}
.table-wrap{{overflow:auto}}table{{width:100%;border-collapse:collapse;font-size:13px}}th{{background:#f8fafc;color:#475569;border-bottom:1px solid #e2e8f0;padding:10px;text-align:right;white-space:nowrap}}td{{border-bottom:1px solid #eef2f7;color:#334155;padding:9px 10px;text-align:right;white-space:nowrap}}th:first-child,th:nth-child(2),td:first-child,td:nth-child(2){{text-align:left}}tr:hover td{{background:#f8fafc}}.summary-row{{font-weight:800;background:#f8fafc}}.red{{color:#b91c1c;font-weight:800}}.green{{color:#047857;font-weight:800}}.note{{font-size:12px;color:#7b8794;margin-top:10px}}
@media(max-width:1100px){{.grid-2,.grid-3,.dash{{grid-template-columns:1fr}}.platform-wide canvas{{height:320px}}.header{{padding:24px 18px}}}}
</style>
</head>
<body>
<div class="header"><h1>暗区突围快手直播数据看板</h1><div class="sub">核心指标：近1天UA直播主动心智UA对数 / 游戏直播推流时长（分钟） / 游戏直播内容用户播放数 | 大盘：快手观看人数</div></div>
<div class="container">
<div class="panel">
  <div class="panel-title">数据加载 <span style="font-size:12px;font-weight:400;color:#7b8794">（每周更新时选择新的快手主播数据和大盘数据）</span></div>
  <div class="file-zone">
    <label>快手主播数据</label><input type="file" id="anchorFile" accept=".xlsx" onchange="checkFiles()">
    <label>大盘数据</label><input type="file" id="platformFile" accept=".xlsx" onchange="checkFiles()">
    <button class="btn btn-primary" id="loadBtn" onclick="loadExcelFiles()" disabled>加载数据</button>
    <button class="btn btn-outline" onclick="resetDefaultData()">恢复默认数据</button>
    <span class="status" id="loadStatus">请选择两个 Excel 文件</span>
  </div>
</div>
<div class="panel">
  <div class="panel-title">数据查询条件</div>
  <div class="row">
    <label>日期1</label><select id="date1"></select>
    <label>日期2</label><select id="date2"></select>
    <label>指标</label><select id="metric" onchange="switchMetric(this.value)"><option value="ua">主动心智UA</option><option value="duration">推流时长（分钟）</option><option value="play">内容播放用户数</option></select>
    <button class="btn btn-primary" onclick="updateAll()">查询</button>
  </div>
  <div class="row">
    <label>搜索主播</label><input id="searchBox" placeholder="输入主播名..." oninput="filterAnchors()">
    <button class="btn btn-outline" onclick="selectAll()">全选</button>
    <button class="btn btn-outline" onclick="clearAll()">清空</button>
  </div>
  <div class="row"><label>主播</label><div class="anchor-wrap"><div class="anchor-tags" id="anchorTags"></div></div></div>
</div>
<div class="stats" id="stats"></div>
<div class="grid-2">
  <div class="card"><div class="section-title">亮点主播 Top10</div><div class="rank-list" id="spotlightList"></div></div>
  <div class="card"><div class="section-title">当前指标 Top10</div><div class="rank-list" id="currentTopList"></div></div>
</div>
<div class="dash">
  <div class="chart-box small"><div class="chart-title">亮点主播双指标增长对比</div><canvas id="spotlightChart"></canvas></div>
</div>
<div class="grid-3" id="metricTopGrid"></div>
<div class="tabs"><button class="tab active" onclick="switchMetric('ua')">主动心智UA</button><button class="tab" onclick="switchMetric('duration')">推流时长</button><button class="tab" onclick="switchMetric('play')">播放用户数</button></div>
<div class="table-wrap"><h3 id="tableTitle">对比表</h3><table><thead id="thead"></thead><tbody id="tbody"></tbody></table><div class="note">环比=(日期2-日期1)/日期1×100%；红色代表上涨，绿色代表下降。</div></div>
<div class="table-wrap">
  <h3>每周大盘数据汇总 <span style="font-size:12px;font-weight:400;color:#7b8794">（数据源：快手大盘情况 - 观看人数）</span></h3>
  <div class="row">
    <label>起始</label><select id="weeklyStart" onchange="updateWeekly()"></select>
    <label>结束</label><select id="weeklyEnd" onchange="updateWeekly()"></select>
    <button class="btn btn-outline" onclick="resetWeekly()">重置</button>
  </div>
  <table><thead><tr><th>周</th><th>日期范围</th><th>大盘观看人数</th><th>天数</th><th>日均观看</th><th>环比变化</th></tr></thead><tbody id="weeklyBody"></tbody></table>
  <div class="chart-box platform-wide" style="margin-top:18px">
    <div class="chart-head">
      <div class="chart-title">快手大盘观看人数趋势</div>
      <div class="platform-controls">
        <label>标记日期1</label><select id="platformMark1" onchange="drawPlatform()"></select>
        <label>标记日期2</label><select id="platformMark2" onchange="drawPlatform()"></select>
        <span class="summary" id="platformMarkSummary"></span>
      </div>
    </div>
    <canvas id="platformChart"></canvas><div id="platformTip" class="tooltip"></div>
  </div>
</div>
</div>
<script src="xlsx.full.min.js" defer></script>
<script>
const INIT_PAYLOAD={json.dumps(payload, ensure_ascii=False)};
let ACTIVE_PAYLOAD=JSON.parse(JSON.stringify(INIT_PAYLOAD));
let DATA={{ua:ACTIVE_PAYLOAD.ua,duration:ACTIVE_PAYLOAD.duration,play:ACTIVE_PAYLOAD.play}};
let DATES=[...ACTIVE_PAYLOAD.dates], ANCHORS=[...ACTIVE_PAYLOAD.anchors], PLATFORM={{...ACTIVE_PAYLOAD.platform}}, PLATFORM_DATES=[...ACTIVE_PAYLOAD.platformDates];
let PLATFORM_START=ACTIVE_PAYLOAD.platformStart, PLATFORM_END=ACTIVE_PAYLOAD.platformEnd;
let PLATFORM_VIEW_DATES=[];
const LABEL={{ua:'近1天UA直播主动心智UA对数',duration:'游戏直播推流时长（分钟）',play:'游戏直播内容用户播放数'}};
const SHORT={{ua:'主动心智UA',duration:'推流时长',play:'播放用户数'}};
let current='ua';
if(window.CanvasRenderingContext2D&&!CanvasRenderingContext2D.prototype.roundRect){{CanvasRenderingContext2D.prototype.roundRect=function(x,y,w,h,r){{r=Math.min(r||0,Math.abs(w)/2,Math.abs(h)/2);this.moveTo(x+r,y);this.lineTo(x+w-r,y);this.quadraticCurveTo(x+w,y,x+w,y+r);this.lineTo(x+w,y+h-r);this.quadraticCurveTo(x+w,y+h,x+w-r,y+h);this.lineTo(x+r,y+h);this.quadraticCurveTo(x,y+h,x,y+h-r);this.lineTo(x,y+r);this.quadraticCurveTo(x,y,x+r,y);return this}}}}
function num(v){{return v===undefined||v===null?null:Number(v)}}
function fmt(v,m){{if(v===null||v===undefined||isNaN(v))return '-'; if(m==='duration')return v.toLocaleString(undefined,{{maximumFractionDigits:1}}); return Math.round(v).toLocaleString()}}
function chg(a,b){{if(a===null||b===null||a===0)return null;return (b-a)/a*100}}
function fg(g){{if(g===null)return '-';return (g>0?'↑':g<0?'↓':'→')+' '+Math.abs(g).toFixed(2)+'%'}}
function cls(g){{return g>0?'red':g<0?'green':''}}
function selectedAnchors(){{return Array.from(document.querySelectorAll('.anchor-tag.selected')).map(x=>x.dataset.name)}}
function metricRows(metric,d1,d2,anchors){{return anchors.map(a=>{{let ds=DATA[metric][a]||{{}},v1=num(ds[d1]),v2=num(ds[d2]); if(v1===null&&v2===null)return null; return {{a,v1,v2,df:(v1!==null&&v2!==null?v2-v1:null),g:chg(v1,v2)}}}}).filter(Boolean)}}
function applyPayload(payload){{ACTIVE_PAYLOAD=payload;DATA={{ua:payload.ua,duration:payload.duration,play:payload.play}};DATES=[...payload.dates];ANCHORS=[...payload.anchors];PLATFORM={{...payload.platform}};PLATFORM_DATES=[...payload.platformDates];PLATFORM_START=payload.platformStart;PLATFORM_END=payload.platformEnd;PLATFORM_VIEW_DATES=PLATFORM_DATES.filter(d=>d>=PLATFORM_START&&d<=PLATFORM_END);let d1=document.getElementById('date1'),d2=document.getElementById('date2');d1.innerHTML='';d2.innerHTML='';DATES.forEach(d=>{{d1.innerHTML+=`<option value="${{d}}">${{d}}</option>`;d2.innerHTML+=`<option value="${{d}}">${{d}}</option>`}});d1.value=payload.defaultD1||DATES[0]||'';d2.value=payload.defaultD2||DATES[DATES.length-1]||'';let pm1=document.getElementById('platformMark1'),pm2=document.getElementById('platformMark2'),ws=document.getElementById('weeklyStart'),we=document.getElementById('weeklyEnd');pm1.innerHTML='';pm2.innerHTML='';ws.innerHTML='';we.innerHTML='';PLATFORM_VIEW_DATES.forEach(d=>{{pm1.innerHTML+=`<option value="${{d}}">${{d}}</option>`;pm2.innerHTML+=`<option value="${{d}}">${{d}}</option>`;ws.innerHTML+=`<option value="${{d}}">${{d}}</option>`;we.innerHTML+=`<option value="${{d}}">${{d}}</option>`}});pm1.value=PLATFORM_VIEW_DATES.includes(d1.value)?d1.value:(PLATFORM_VIEW_DATES[0]||'');pm2.value=PLATFORM_VIEW_DATES.includes(d2.value)?d2.value:(PLATFORM_VIEW_DATES[PLATFORM_VIEW_DATES.length-1]||'');ws.value=PLATFORM_START;we.value=PLATFORM_END;document.getElementById('anchorTags').innerHTML=ANCHORS.map(a=>`<span class="anchor-tag selected" data-name="${{a}}" onclick="this.classList.toggle('selected');updateAll()">${{a}}</span>`).join('');updateAll();updateWeekly();}}
function init(){{applyPayload(ACTIVE_PAYLOAD);}}
function filterAnchors(){{let q=document.getElementById('searchBox').value.toLowerCase();document.querySelectorAll('.anchor-tag').forEach(t=>t.classList.toggle('hidden',!t.dataset.name.toLowerCase().includes(q)))}}
function selectAll(){{document.querySelectorAll('.anchor-tag:not(.hidden)').forEach(t=>t.classList.add('selected'));updateAll()}}
function clearAll(){{document.querySelectorAll('.anchor-tag').forEach(t=>t.classList.remove('selected'));updateAll()}}
function switchMetric(m){{current=m;document.getElementById('metric').value=m;document.querySelectorAll('.tab').forEach(b=>b.classList.toggle('active',b.textContent.includes(SHORT[m].slice(0,2))));updateAll()}}
function rankRow(i,name,val,meta){{return `<div class="rank-row"><div class="rank-no">${{i+1}}</div><div><div class="rank-name">${{name}}</div><div class="rank-meta">${{meta}}</div></div><div class="rank-value">${{val}}</div></div>`}}
function updateAll(){{let d1=document.getElementById('date1').value,d2=document.getElementById('date2').value,anchors=selectedAnchors();updateTable(d1,d2,anchors);updateCards(d1,d2,anchors);updateTop(d1,d2);drawPlatform();}}
function updateTable(d1,d2,anchors){{let rows=metricRows(current,d1,d2,anchors).sort((a,b)=>Math.abs(b.g||0)-Math.abs(a.g||0)),h='',t1=0,t2=0;thead.innerHTML=`<tr><th>#</th><th>主播</th><th>${{d1}}</th><th>${{d2}}</th><th>增长值</th><th>环比</th></tr>`;rows.forEach((r,i)=>{{if(r.v1!==null)t1+=r.v1;if(r.v2!==null)t2+=r.v2;h+=`<tr><td>${{i+1}}</td><td>${{r.a}}</td><td>${{fmt(r.v1,current)}}</td><td>${{fmt(r.v2,current)}}</td><td class="${{cls(r.g)}}">${{r.df===null?'-':(r.df>=0?'+':'')+fmt(r.df,current)}}</td><td class="${{cls(r.g)}}">${{fg(r.g)}}</td></tr>`}});let tg=chg(t1,t2);h+=`<tr class="summary-row"><td>-</td><td>合计(${{rows.length}}位)</td><td>${{fmt(t1,current)}}</td><td>${{fmt(t2,current)}}</td><td class="${{cls(tg)}}">${{(t2>=t1?'+':'')+fmt(t2-t1,current)}}</td><td class="${{cls(tg)}}">${{fg(tg)}}</td></tr>`;tbody.innerHTML=h;tableTitle.textContent=LABEL[current]+' 对比 ('+d1+' vs '+d2+')';}}
function updateCards(d1,d2,anchors){{let rows=metricRows(current,d1,d2,anchors),t1=0,t2=0,up=0,down=0,best=null;rows.forEach(r=>{{if(r.v1)t1+=r.v1;if(r.v2)t2+=r.v2;if(r.g>0)up++;if(r.g<0)down++;if(r.g!==null&&r.g>0&&(!best||r.g>best.g))best=r}});let tg=chg(t1,t2);stats.innerHTML=`<div class="stat"><div class="label">${{d1}} 总${{SHORT[current]}}</div><div class="value">${{fmt(t1,current)}}</div></div><div class="stat"><div class="label">${{d2}} 总${{SHORT[current]}}</div><div class="value">${{fmt(t2,current)}}</div><div class="change ${{cls(tg)}}">环比 ${{fg(tg)}}</div></div><div class="stat"><div class="label">主播变动</div><div class="value"><span class="red">${{up}}↑</span> / <span class="green">${{down}}↓</span></div><div class="change">${{rows.length}}位主播</div></div><div class="stat"><div class="label">涨幅最大</div><div class="value">${{best?best.a:'-'}}</div><div class="change red">${{best?fg(best.g):'-'}}</div></div>`}}
function updateTop(d1,d2){{let anchors=ANCHORS;let cur=metricRows(current,d1,d2,anchors).filter(r=>r.v2!==null).sort((a,b)=>(b.v2||0)-(a.v2||0)).slice(0,10);currentTopList.innerHTML=cur.map((r,i)=>rankRow(i,r.a,fmt(r.v2,current),d2+' · 环比 '+fg(r.g))).join('');let ua=metricRows('ua',d1,d2,anchors),play=metricRows('play',d1,d2,anchors),um={{}},pm={{}},spot=[];ua.forEach(r=>um[r.a]=r);play.forEach(r=>pm[r.a]=r);anchors.forEach(a=>{{let u=um[a],p=pm[a];if(u&&p&&u.g>0&&p.g>0)spot.push({{a,ug:u.g,pg:p.g,score:u.g+p.g}})}});spot.sort((a,b)=>b.score-a.score);spotlightList.innerHTML=(spot.length?spot.slice(0,10).map((r,i)=>rankRow(i,r.a,'+'+r.score.toFixed(1)+'%','UA '+fg(r.ug)+' · 播放 '+fg(r.pg))).join(''):'<div class="note">当前对比暂无双增长主播</div>');drawSpotlight(spot.slice(0,10));metricTopGrid.innerHTML=['ua','duration','play'].map(m=>{{let rows=metricRows(m,d1,d2,anchors).filter(r=>r.v2!==null).sort((a,b)=>(b.v2||0)-(a.v2||0)).slice(0,10);return `<div class="card"><div class="section-title">${{SHORT[m]}} Top10</div><div class="rank-list">${{rows.map((r,i)=>rankRow(i,r.a,fmt(r.v2,m),d2+' · 环比 '+fg(r.g))).join('')}}</div></div>`}}).join('');}}
function canvas(id){{let c=document.getElementById(id),r=c.getBoundingClientRect(),d=window.devicePixelRatio||1;c.width=r.width*d;c.height=r.height*d;let x=c.getContext('2d');x.setTransform(d,0,0,d,0,0);x.clearRect(0,0,r.width,r.height);return {{c,x,w:r.width,h:r.height}}}}
function roundRect(ctx,x,y,w,h,r){{ctx.beginPath();ctx.roundRect(x,y,w,h,r);ctx.fill()}}
function drawSpotlight(rows){{let {{x,w,h}}=canvas('spotlightChart');if(!rows.length){{x.fillStyle='#94a3b8';x.fillText('暂无双增长数据',20,40);return}}let max=Math.max(...rows.map(r=>Math.max(r.ug,r.pg))),pad={{l:80,r:30,t:12,b:18}},gh=(h-pad.t-pad.b)/Math.min(6,rows.length),bh=Math.max(6,gh*.23);rows.slice(0,6).forEach((r,i)=>{{let y=pad.t+i*gh+gh*.22,w1=(w-pad.l-pad.r)*r.ug/max,w2=(w-pad.l-pad.r)*r.pg/max;x.font='11px Microsoft YaHei';x.textAlign='right';x.fillStyle='#334155';x.fillText(r.a,pad.l-8,y+bh);x.fillStyle='rgba(15,23,42,.06)';roundRect(x,pad.l,y,w-pad.l-pad.r,bh,6);roundRect(x,pad.l,y+bh+5,w-pad.l-pad.r,bh,6);x.fillStyle='#64748b';roundRect(x,pad.l,y,w1,bh,6);x.fillStyle='#d97706';roundRect(x,pad.l,y+bh+5,w2,bh,6);x.textAlign='left';x.fillStyle='#64748b';x.fillText(r.ug.toFixed(1)+'%',pad.l+w1+5,y+bh/2+1);x.fillStyle='#d97706';x.fillText(r.pg.toFixed(1)+'%',pad.l+w2+5,y+bh+5+bh/2+1)}})}}
function drawPlatform(){{let {{c,x,w,h}}=canvas('platformChart'),dates=PLATFORM_VIEW_DATES,vals=dates.map(d=>PLATFORM[d]);if(!dates.length)return;let pad={{l:72,r:30,t:22,b:54}},mn=Math.min(...vals),mx=Math.max(...vals);mn=Math.floor(mn/10000)*10000;mx=Math.ceil(mx/10000)*10000;if(mx===mn)mx=mn+1;function px(i){{return dates.length>1?pad.l+(w-pad.l-pad.r)*i/(dates.length-1):w/2}}function py(v){{return pad.t+(h-pad.t-pad.b)*(1-(v-mn)/(mx-mn))}}function shortDate(d){{let p=d.split('/');return Number(p[1])+'/'+Number(p[2])}}function renderMarks(){{let mark1=document.getElementById('platformMark1').value,mark2=document.getElementById('platformMark2').value,marks=[mark1,mark2].filter(Boolean),markVals=[],used=[];marks.forEach((d,mi)=>{{let idx=dates.indexOf(d);if(idx<0)return;let v=PLATFORM[d],xx=px(idx),yy=py(v);markVals.push({{d,v}});x.strokeStyle=mi===0?'rgba(100,116,139,.45)':'rgba(217,119,6,.45)';x.lineWidth=1.5;x.setLineDash([5,4]);x.beginPath();x.moveTo(xx,pad.t);x.lineTo(xx,h-pad.b);x.stroke();x.setLineDash([]);x.beginPath();x.arc(xx,yy,6,0,Math.PI*2);x.fillStyle=mi===0?'#64748b':'#d97706';x.fill();x.strokeStyle='#fff';x.lineWidth=2;x.stroke();let label=d+'  '+Math.round(v).toLocaleString();x.font='700 12px Microsoft YaHei';let tw=x.measureText(label).width+16,tx=Math.min(Math.max(xx-tw/2,pad.l),w-pad.r-tw);let above=yy-pad.t>48,ty=above?yy-34:yy+14;ty=Math.min(Math.max(ty,pad.t+4),h-pad.b-28);used.forEach(u=>{{if(Math.abs(tx-u.tx)<tw&&Math.abs(ty-u.ty)<28)ty=ty+30}});ty=Math.min(ty,h-pad.b-28);used.push({{tx,ty}});x.strokeStyle=mi===0?'rgba(100,116,139,.35)':'rgba(217,119,6,.35)';x.lineWidth=1;x.beginPath();x.moveTo(xx,yy);x.lineTo(Math.min(Math.max(xx,tx+8),tx+tw-8),above?ty+24:ty);x.stroke();x.fillStyle=mi===0?'#64748b':'#d97706';x.beginPath();x.roundRect(tx,ty,tw,24,8);x.fill();x.fillStyle='#fff';x.textAlign='center';x.textBaseline='alphabetic';x.fillText(label,tx+tw/2,ty+16)}});let summary=document.getElementById('platformMarkSummary');if(markVals.length===2){{let g=chg(markVals[0].v,markVals[1].v),diff=markVals[1].v-markVals[0].v;summary.innerHTML=`${{markVals[0].d}} → ${{markVals[1].d}}：${{diff>=0?'+':''}}${{Math.round(diff).toLocaleString()}}（${{fg(g)}}）`;summary.className='summary '+cls(g)}}else{{summary.textContent=''}}}}function renderBase(){{x.clearRect(0,0,w,h);x.strokeStyle='#e2e8f0';x.fillStyle='#7b8794';x.font='12px Microsoft YaHei';for(let i=0;i<=5;i++){{let y=pad.t+(h-pad.t-pad.b)*i/5;x.beginPath();x.moveTo(pad.l,y);x.lineTo(w-pad.r,y);x.stroke();x.textAlign='right';x.fillText(Math.round((mx-(mx-mn)*i/5)/10000)+'万',pad.l-10,y+4)}}let step=Math.max(1,Math.ceil(dates.length/12));x.textAlign='center';x.textBaseline='top';x.fillStyle='#64748b';x.font='12px Microsoft YaHei';dates.forEach((d,i)=>{{if(i%step===0||i===dates.length-1){{x.fillText(shortDate(d),px(i),h-pad.b+18)}}}});x.beginPath();vals.forEach((v,i)=>{{let xx=px(i),yy=py(v);if(i)x.lineTo(xx,yy);else x.moveTo(xx,yy)}});x.strokeStyle='#0f172a';x.lineWidth=2.6;x.stroke();renderMarks()}}renderBase();c.onmousemove=e=>{{let rect=c.getBoundingClientRect(),mxp=e.clientX-rect.left,idx=0,dist=999;dates.forEach((d,i)=>{{let dd=Math.abs(px(i)-mxp);if(dd<dist){{dist=dd;idx=i}}}});if(dist>24){{platformTip.style.display='none';renderBase();return}}renderBase();let xx=px(idx),yy=py(vals[idx]);x.beginPath();x.arc(xx,yy,4.5,0,Math.PI*2);x.fillStyle='#0f172a';x.fill();platformTip.textContent=dates[idx]+'  '+Math.round(vals[idx]).toLocaleString();platformTip.style.display='block';platformTip.style.left=Math.min(xx+12,w-190)+'px';platformTip.style.top=Math.max(12,yy-36)+'px'}};c.onmouseleave=()=>{{platformTip.style.display='none';renderBase()}};}}
function checkFiles(){{let af=anchorFile.files[0],pf=platformFile.files[0];loadBtn.disabled=!(af&&pf);if(af&&pf){{loadStatus.textContent='已选择：'+af.name+' / '+pf.name;loadStatus.className='status ok'}}else{{loadStatus.textContent=af||pf?'还需选择另一个 Excel 文件':'请选择两个 Excel 文件';loadStatus.className='status'}}}}
function excelDate(v){{if(v===undefined||v===null||v==='')return '';if(v instanceof Date)return v.getFullYear()+'/'+(v.getMonth()+1)+'/'+v.getDate();let s=String(v).trim();let m=s.match(/^(\\d{{4}})(\\d{{2}})(\\d{{2}})$/);if(m)return m[1]+'/'+Number(m[2])+'/'+Number(m[3]);m=s.match(/^(\\d{{1,2}})\\/(\\d{{1,2}})\\/(\\d{{2}})$/);if(m)return '20'+m[3]+'/'+Number(m[1])+'/'+Number(m[2]);m=s.match(/^(\\d{{4}})[\\/-](\\d{{1,2}})[\\/-](\\d{{1,2}})$/);if(m)return m[1]+'/'+Number(m[2])+'/'+Number(m[3]);let n=Number(s);if(!isNaN(n)&&n>30000&&n<60000){{let d=new Date(Date.UTC(1899,11,30+n));return d.getUTCFullYear()+'/'+(d.getUTCMonth()+1)+'/'+d.getUTCDate()}}return s}}
function dateSort(a,b){{let pa=a.split('/').map(Number),pb=b.split('/').map(Number);return pa[0]-pb[0]||pa[1]-pb[1]||pa[2]-pb[2]}}
function parseDateObj(s){{let p=s.split('/').map(Number);return new Date(p[0],p[1]-1,p[2])}}
function fmtDateObj(d){{return d.getFullYear()+'/'+(d.getMonth()+1)+'/'+d.getDate()}}
function weekLabel(date){{let m=date.getMonth()+1,first=new Date(date.getFullYear(),date.getMonth(),1),firstMon=new Date(first);let off=firstMon.getDay()===0?-6:1-firstMon.getDay();firstMon.setDate(firstMon.getDate()+off);let n=Math.floor((date-firstMon)/(7*86400000))+1;return m+'月W'+n}}
function updateWeekly(){{let sd=parseDateObj(document.getElementById('weeklyStart').value),ed=parseDateObj(document.getElementById('weeklyEnd').value);if(sd>ed){{let t=sd;sd=ed;ed=t}}PLATFORM_START=fmtDateObj(sd);PLATFORM_END=fmtDateObj(ed);PLATFORM_VIEW_DATES=PLATFORM_DATES.filter(d=>d>=PLATFORM_START&&d<=PLATFORM_END);let pm1=document.getElementById('platformMark1'),pm2=document.getElementById('platformMark2'),old1=pm1.value,old2=pm2.value;pm1.innerHTML='';pm2.innerHTML='';PLATFORM_VIEW_DATES.forEach(d=>{{pm1.innerHTML+=`<option value="${{d}}">${{d}}</option>`;pm2.innerHTML+=`<option value="${{d}}">${{d}}</option>`}});pm1.value=PLATFORM_VIEW_DATES.includes(old1)?old1:(PLATFORM_VIEW_DATES[0]||'');pm2.value=PLATFORM_VIEW_DATES.includes(old2)?old2:(PLATFORM_VIEW_DATES[PLATFORM_VIEW_DATES.length-1]||'');let cur=new Date(sd),dow=cur.getDay();cur.setDate(cur.getDate()+(dow===0?-6:1-dow));let weeks=[];while(cur<=ed){{let ws=new Date(cur),we=new Date(cur);we.setDate(we.getDate()+6);let start=new Date(ws<sd?sd:ws),end=new Date(we>ed?ed:we),total=0,days=0,d=new Date(start);while(d<=end){{let key=fmtDateObj(d);if(PLATFORM[key]!==undefined){{total+=PLATFORM[key];days++}}d.setDate(d.getDate()+1)}}if(days>0)weeks.push({{name:weekLabel(ws),range:(start.getMonth()+1)+'.'+start.getDate()+'-'+(end.getMonth()+1)+'.'+end.getDate(),total,days,avg:total/days}});cur.setDate(cur.getDate()+7)}}let h='';weeks.forEach((w,i)=>{{let g=i&&weeks[i-1].total?chg(weeks[i-1].total,w.total):null;h+=`<tr><td style="font-weight:800;text-align:left">${{w.name}}</td><td style="text-align:left">${{w.range}}</td><td>${{Math.round(w.total).toLocaleString()}}</td><td>${{w.days}}</td><td>${{Math.round(w.avg).toLocaleString()}}</td><td class="${{cls(g)}}">${{fg(g)}}</td></tr>`}});weeklyBody.innerHTML=h;drawPlatform()}}
function resetWeekly(){{document.getElementById('weeklyStart').value=PLATFORM_START;document.getElementById('weeklyEnd').value=PLATFORM_END;updateWeekly()}}
function parseNumber(v){{if(v===undefined||v===null)return null;let n=Number(String(v).replace(/,/g,'').replace(/，/g,'').trim());return isNaN(n)?null:n}}
function mergeData(){{let out={{}};Array.from(arguments).forEach(part=>{{Object.keys(part).forEach(a=>{{out[a]=out[a]||{{}};Object.keys(part[a]).forEach(d=>out[a][d]=(out[a][d]||0)+part[a][d])}})}});return out}}
function sheetRows(wb,name){{let ws=wb.Sheets[name];return ws?XLSX.utils.sheet_to_json(ws,{{header:1,raw:false,defval:''}}):[]}}
function parseAnchorNames(wb){{let rows=sheetRows(wb,'主播名单'),names=[],idToName={{}};rows.slice(1).forEach(r=>{{let name=String(r[0]||'').trim(),uid=String(r[1]||'').trim();if(name&&uid){{if(!names.includes(name))names.push(name);idToName[uid]=name}}}});return {{names,idToName}}}}
function parseMetricSheet(wb,name,idToName){{let rows=sheetRows(wb,name);if(rows.length<3)return {{}};let header=rows[1],cols={{}};header.forEach((c,i)=>{{let d=excelDate(c);if(/^\\d{{4}}\\/\\d{{1,2}}\\/\\d{{1,2}}$/.test(d))cols[i]=d}});let data={{}};rows.slice(2).forEach(r=>{{let raw=String(r[0]||'').trim(),uid=String(r[1]||'').trim(),a=idToName[uid]||raw;if(!a)return;data[a]=data[a]||{{}};Object.keys(cols).forEach(k=>{{let v=parseNumber(r[Number(k)]);if(v!==null)data[a][cols[k]]=(data[a][cols[k]]||0)+v}})}});return data}}
function parsePlatformWorkbook(wb){{let rows=sheetRows(wb,'快手大盘情况');if(!rows.length)return {{}};let header=rows[0].map(x=>String(x||'').trim()),di=header.indexOf('日期'),vi=header.indexOf('观看人数');if(di<0)di=1;if(vi<0)throw new Error('大盘表找不到“观看人数”列');let data={{}};rows.slice(1).forEach(r=>{{let d=excelDate(r[di]),v=parseNumber(r[vi]);if(/^\\d{{4}}\\/\\d{{1,2}}\\/\\d{{1,2}}$/.test(d)&&v!==null)data[d]=v}});return data}}
function buildPayloadFromWorkbooks(anchorWb,platformWb){{let info=parseAnchorNames(anchorWb),idToName=info.idToName;let ua=mergeData(parseMetricSheet(anchorWb,'4月主动看播天数',idToName),parseMetricSheet(anchorWb,'5月近1天UA直播主动心智UA对数',idToName));let duration=mergeData(parseMetricSheet(anchorWb,'4月游戏直播推流时长(分钟)',idToName),parseMetricSheet(anchorWb,'5月游戏直播推流时长（分钟）',idToName));let play=mergeData(parseMetricSheet(anchorWb,'4月游戏直播内容播放用户数',idToName),parseMetricSheet(anchorWb,'5月游戏直播内容用户播放数',idToName));let platform=parsePlatformWorkbook(platformWb);let ds=new Set();[ua,duration,play].forEach(metric=>Object.values(metric).forEach(v=>Object.keys(v).forEach(d=>ds.add(d))));let dates=[...ds].sort(dateSort),anchors=[...new Set([...Object.keys(ua),...Object.keys(duration),...Object.keys(play)])].sort((a,b)=>{{let ia=info.names.indexOf(a),ib=info.names.indexOf(b);return (ia<0?9999:ia)-(ib<0?9999:ib)||a.localeCompare(b)}});let pdates=Object.keys(platform).sort(dateSort);return {{ua,duration,play,dates,anchors,platform,platformDates:pdates,defaultD1:dates.length>=8?dates[dates.length-8]:(dates[0]||''),defaultD2:dates[dates.length-1]||'',platformStart:pdates.includes('2026/3/30')?'2026/3/30':(pdates[0]||''),platformEnd:pdates[pdates.length-1]||''}}}}
function readWorkbook(file){{return new Promise((resolve,reject)=>{{let reader=new FileReader();reader.onload=e=>{{try{{resolve(XLSX.read(new Uint8Array(e.target.result),{{type:'array'}}))}}catch(err){{reject(err)}}}};reader.onerror=()=>reject(new Error('文件读取失败：'+file.name));reader.readAsArrayBuffer(file)}})}}
async function loadExcelFiles(){{if(typeof XLSX==='undefined'){{alert('xlsx.full.min.js 加载失败，请确认文件夹内有该文件');return}}let af=anchorFile.files[0],pf=platformFile.files[0];if(!af||!pf)return;try{{loadStatus.textContent='正在读取并解析...';loadStatus.className='status';let awb=await readWorkbook(af),pwb=await readWorkbook(pf);let payload=buildPayloadFromWorkbooks(awb,pwb);applyPayload(payload);loadStatus.textContent='数据加载完成：'+payload.anchors.length+'位主播，'+payload.dates.length+'个日期';loadStatus.className='status ok'}}catch(err){{console.error(err);loadStatus.textContent='解析失败：'+err.message;loadStatus.className='status err';alert('数据解析失败：'+err.message)}}}}
function resetDefaultData(){{anchorFile.value='';platformFile.value='';loadBtn.disabled=true;loadStatus.textContent='已恢复默认内置数据';loadStatus.className='status ok';applyPayload(JSON.parse(JSON.stringify(INIT_PAYLOAD)))}}
window.addEventListener('resize',()=>{{clearTimeout(window._rs);window._rs=setTimeout(updateAll,160)}});init();
</script>
</body>
</html>"""

OUTPUT_HTML.write_text(html, encoding="utf-8")
print(f"Saved: {OUTPUT_HTML}")
print(f"Anchors: {len(all_anchors)}; Dates: {all_dates[0] if all_dates else '?'} - {all_dates[-1] if all_dates else '?'}; Platform days: {len(platform_dates)}")
