"""
解析神策元数据 + 埋点整合事件表 + 指标知识库，生成可搜索的 HTML 页面。
用法: python build_search.py
输出: search.html
"""
import json, os
import openpyxl

DIR = os.path.dirname(os.path.abspath(__file__))
META_FILE = os.path.join(DIR, "神策事件元数据.xlsx")
DOC_FILE = os.path.join(DIR, "国内OP埋点整合-更新至11.16.18.0.xlsx")
OUTPUT = os.path.join(DIR, "search.html")


def load_meta():
    wb = openpyxl.load_workbook(META_FILE)
    events = {}
    for row in wb["事件列表"].iter_rows(min_row=2, values_only=True):
        name = row[0] or ""
        events[name] = {
            "name": name, "display": row[1] or "", "type": row[2] or "",
            "builtin": row[3] or "", "visible": row[4] or "",
            "enabled": row[5] or "", "has_data": row[6] or "",
        }
    props = {}
    for row in wb["属性明细"].iter_rows(min_row=2, values_only=True):
        ev = row[0] or ""
        props.setdefault(ev, []).append({
            "name": row[3] or "", "display": row[4] or "",
            "prop_type": row[5] or "", "data_type": row[6] or "",
            "builtin": row[7] or "", "visible": row[8] or "",
            "enabled": row[9] or "",
        })
    return events, props


def load_doc():
    wb = openpyxl.load_workbook(DOC_FILE)
    ws = wb["事件表"]
    events = {}
    cur = None
    cur_name = None
    for i in range(2, ws.max_row + 1):
        r = [ws.cell(i, j).value for j in range(1, 11)]
        if r[1]:
            cur_name = r[1]
            cur = {
                "biz": r[0] or "", "name": cur_name, "display": r[2] or "",
                "trigger": r[7] or "", "remark": r[8] or "",
                "platform": r[9] or "", "props": [],
            }
            if r[3] and r[3] != "$预置属性":
                cur["props"].append({
                    "name": r[3] or "", "display": r[4] or "",
                    "data_type": r[5] or "", "desc": r[6] or "",
                })
            events[cur_name] = cur
        elif r[3] and cur:
            cur["props"].append({
                "name": r[3] or "", "display": r[4] or "",
                "data_type": r[5] or "", "desc": r[6] or "",
            })
    return events


def load_metrics():
    wb = openpyxl.load_workbook(DOC_FILE)
    ws = wb["指标配置知识库"]
    metrics = []
    for i in range(3, ws.max_row + 1):
        r = [ws.cell(i, j).value for j in range(1, 9)]
        if r[1]:
            metrics.append({
                "biz": str(r[0] or ""), "desc": str(r[1] or ""),
                "analysis": str(r[2] or ""), "model": str(r[3] or ""),
                "link": str(r[4] or ""), "events": str(r[5] or ""),
                "filters": str(r[6] or ""),
            })
    return metrics


def merge_data(meta_events, meta_props, doc_events):
    """以神策元数据为主，埋点文档补充业务信息"""
    merged = []
    for name, ev in meta_events.items():
        item = dict(ev)
        item["props"] = meta_props.get(name, [])
        doc = doc_events.get(name)
        if doc:
            item["biz"] = doc.get("biz", "")
            item["trigger"] = doc.get("trigger", "")
            item["platform"] = doc.get("platform", "")
            item["remark"] = doc.get("remark", "")
            item["doc_props"] = doc.get("props", [])
        else:
            item["biz"] = item["trigger"] = item["platform"] = item["remark"] = ""
            item["doc_props"] = []
        merged.append(item)
    # 仅在文档中有的事件也加进来
    for name, doc in doc_events.items():
        if name not in meta_events:
            merged.append({
                "name": name, "display": doc.get("display", ""),
                "type": "文档记录", "builtin": "否", "visible": "",
                "enabled": "", "has_data": "",
                "biz": doc.get("biz", ""), "trigger": doc.get("trigger", ""),
                "platform": doc.get("platform", ""), "remark": doc.get("remark", ""),
                "props": [], "doc_props": doc.get("props", []),
            })
    return merged


def build_html(events, metrics):
    data = json.dumps({"events": events, "metrics": metrics}, ensure_ascii=False)

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<title>埋点事件查询</title>
<style>
* {{ margin:0; padding:0; box-sizing:border-box; }}
body {{ font-family:-apple-system,sans-serif; background:#f5f7fa; padding:20px; }}
.search-box {{ max-width:900px; margin:0 auto 20px; }}
.search-box h1 {{ font-size:20px; margin-bottom:12px; color:#333; }}
.search-box input {{ width:100%; padding:12px 16px; font-size:16px; border:2px solid #ddd; border-radius:8px; outline:none; }}
.search-box input:focus {{ border-color:#4472C4; }}
.hint {{ color:#999; font-size:13px; margin-top:6px; }}
.keywords {{ margin-top:8px; }}
.keywords span {{ display:inline-block; padding:3px 10px; margin:3px 4px 3px 0; background:#e8f0fe; color:#1a73e8; border-radius:12px; font-size:13px; }}
.results {{ max-width:900px; margin:0 auto; }}
.section {{ margin-bottom:16px; }}
.section h2 {{ font-size:15px; color:#4472C4; margin-bottom:8px; padding-bottom:4px; border-bottom:2px solid #4472C4; }}
.card {{ background:#fff; border-radius:8px; padding:16px; margin-bottom:10px; box-shadow:0 1px 3px rgba(0,0,0,.1); }}
.card h3 {{ font-size:15px; margin-bottom:6px; }}
.card h3 .en {{ color:#666; font-weight:normal; margin-left:8px; font-size:13px; }}
.tag {{ display:inline-block; padding:2px 8px; border-radius:4px; font-size:12px; margin-right:5px; margin-bottom:3px; }}
.tag-type {{ background:#e8f0fe; color:#1a73e8; }}
.tag-biz {{ background:#fef3e0; color:#e65100; }}
.tag-plat {{ background:#e8f5e9; color:#2e7d32; }}
.tag-data {{ background:#f3e5f5; color:#7b1fa2; }}
.tag-y {{ background:#e8f5e9; color:#2e7d32; }}
.tag-n {{ background:#fce4ec; color:#c62828; }}
.tag-model {{ background:#e0f2f1; color:#00695c; }}
.tag-doc {{ background:#fff3e0; color:#e65100; }}
.info {{ font-size:13px; color:#666; margin-bottom:4px; }}
.trigger {{ font-size:12px; color:#888; margin-top:4px; }}
table {{ width:100%; border-collapse:collapse; margin-top:8px; font-size:13px; }}
th {{ background:#f5f7fa; text-align:left; padding:5px 8px; border-bottom:1px solid #e0e0e0; }}
td {{ padding:5px 8px; border-bottom:1px solid #f0f0f0; }}
tr:hover {{ background:#fafafa; }}
.hl {{ background:#fff3cd; padding:0 2px; border-radius:2px; }}
.no-result {{ text-align:center; color:#999; padding:40px; }}
.count {{ color:#999; font-size:13px; margin-left:8px; font-weight:normal; }}
.metric {{ background:#fff; border-left:4px solid #ff9800; border-radius:8px; padding:14px; margin-bottom:10px; box-shadow:0 1px 3px rgba(0,0,0,.1); }}
.metric h3 {{ font-size:14px; margin-bottom:6px; color:#e65100; }}
.metric .analysis {{ font-size:13px; color:#444; line-height:1.6; white-space:pre-wrap; margin-top:6px; background:#fafafa; padding:8px; border-radius:4px; }}
.metric a {{ color:#1a73e8; font-size:13px; }}
.doc-note {{ font-size:12px; color:#999; margin-top:6px; padding-top:6px; border-top:1px dashed #eee; }}
.doc-note b {{ color:#e65100; font-weight:500; }}
.tab-bar {{ display:flex; gap:0; max-width:900px; margin:0 auto 16px; }}
.tab-bar button {{ padding:8px 24px; border:1px solid #ddd; background:#fff; cursor:pointer; font-size:14px; color:#666; }}
.tab-bar button:first-child {{ border-radius:6px 0 0 6px; }}
.tab-bar button:last-child {{ border-radius:0 6px 6px 0; }}
.tab-bar button.active {{ background:#4472C4; color:#fff; border-color:#4472C4; }}
.tab-bar .badge {{ background:rgba(255,255,255,.3); padding:1px 6px; border-radius:8px; font-size:12px; margin-left:6px; }}
.tab-bar button:not(.active) .badge {{ background:#eee; }}
.hidden {{ display:none; }}
.toggle {{ font-size:13px; color:#4472C4; cursor:pointer; margin-top:8px; user-select:none; }}
</style>
</head>
<body>
<div class="search-box">
  <h1>🔍 埋点事件 & 属性查询</h1>
  <input id="q" type="text" placeholder="输入事件名、属性名、中文名搜索（空格分隔多词，支持复合词如 曝光点击率）" autofocus>
  <div class="hint">多词空格分隔 OR 匹配 | 复合词自动拆分</div>
  <div class="keywords" id="kw-tags"></div>
</div>
<div class="tab-bar" id="tabs">
  <button class="active" data-tab="events">📋 事件 & 属性</button>
  <button data-tab="metrics">📊 指标参考</button>
</div>
<div class="results" id="tab-events"></div>
<div class="results hidden" id="tab-metrics"></div>

<script>
const DATA = {data};

const DICT = ['曝光','点击','播放','收藏','分享','下载','搜索','登录','注册','支付','购买',
  '退出','启动','访问','浏览','关注','取关','评论','转发','弹窗','推送','跳转','加载',
  '渗透','留存','转化','活跃','新增','回访','时长','次数','人数','频次','歌曲','歌单',
  '专辑','会员','广告','视频','直播','栏目','页面','按钮','弹窗','横幅','入口',
  '率','量','数','比','值','均值','总量','日均'];

function splitCompound(w) {{
  const r = []; let i = 0;
  while (i < w.length) {{
    let m = '';
    for (const d of DICT) if (w.substring(i).startsWith(d) && d.length > m.length) m = d;
    if (m) {{ r.push(m); i += m.length; }} else i++;
  }}
  return r.length > 1 ? r : [w];
}}

function tokenize(input) {{
  const tokens = input.trim().split(/\\s+/).filter(Boolean);
  const all = [];
  for (const t of tokens) for (const p of splitCompound(t)) if (p) all.push(p);
  return [...new Set(all)];
}}

function hl(text, kws) {{
  if (!kws.length || !text) return String(text || '');
  const re = new RegExp('(' + kws.map(k => k.replace(/[.*+?^${{}}()|[\\]\\\\]/g,'\\\\$&')).join('|') + ')', 'gi');
  return String(text).replace(re, '<span class="hl">$1</span>');
}}

function m(text, kws) {{
  if (!text) return 0;
  const s = String(text).toLowerCase();
  let c = 0;
  for (const k of kws) if (s.includes(k)) c++;
  return c;
}}

function score(ev, kws) {{
  // 匹配度打分
  let s = 0;
  // 事件名/显示名匹配权重最高
  s += m(ev.name, kws) * 10;
  s += m(ev.display, kws) * 10;
  s += m(ev.biz, kws) * 3;
  // 属性匹配
  for (const p of (ev.props || [])) {{
    s += m(p.name, kws) * 2;
    s += m(p.display, kws) * 2;
  }}
  for (const p of (ev.doc_props || [])) {{
    s += m(p.name, kws) * 2;
    s += m(p.display, kws) * 2;
    s += m(p.desc, kws);
  }}
  // 自定义事件（非$开头）加分
  if (!ev.name.startsWith('$')) s += 5;
  // 有数据的加分
  if (ev.has_data === '是') s += 2;
  // 启用的加分
  if (ev.enabled === '是') s += 1;
  return s;
}}

function search(raw) {{
  const evEl = document.getElementById('tab-events');
  const mtEl = document.getElementById('tab-metrics');
  const kwEl = document.getElementById('kw-tags');
  const tabs = document.querySelectorAll('.tab-bar button');
  if (!raw) {{
    evEl.innerHTML = '<div class="no-result">请输入关键词开始搜索</div>';
    mtEl.innerHTML = '<div class="no-result">请输入关键词开始搜索</div>';
    kwEl.innerHTML = '';
    tabs[0].innerHTML = '📋 事件 & 属性';
    tabs[1].innerHTML = '📊 指标参考';
    return;
  }}
  const keywords = tokenize(raw);
  const kws = keywords.map(k => k.toLowerCase());
  kwEl.innerHTML = keywords.length > 1 ? '搜索词: ' + keywords.map(k => '<span>' + k + '</span>').join('') : '';

  // Tab1: 事件 & 属性
  const hits = [];
  for (const ev of DATA.events) {{
    const s = score(ev, kws);
    if (s > 0) hits.push({{ ev, s }});
  }}
  hits.sort((a, b) => b.s - a.s);
  tabs[0].innerHTML = '📋 事件 & 属性 <span class="badge">' + hits.length + '</span>';

  if (hits.length) {{
    let h = '';
    for (const {{ ev }} of hits.slice(0, 60)) {{
      h += '<div class="card"><h3>' + hl(ev.display, keywords) + '<span class="en">' + hl(ev.name, keywords) + '</span></h3>';
      h += '<div class="info">';
      h += '<span class="tag tag-type">' + ev.type + '</span>';
      if (ev.biz) h += '<span class="tag tag-biz">' + hl(ev.biz, keywords) + '</span>';
      if (ev.platform) h += '<span class="tag tag-plat">' + ev.platform + '</span>';
      if (ev.has_data) h += '<span class="tag ' + (ev.has_data==='是'?'tag-y':'tag-n') + '">数据:' + ev.has_data + '</span>';
      if (ev.enabled) h += '<span class="tag ' + (ev.enabled==='是'?'tag-y':'tag-n') + '">启用:' + ev.enabled + '</span>';
      h += '</div>';
      if (ev.trigger) h += '<div class="trigger">触发: ' + ev.trigger + '</div>';
      const props = ev.props || [];
      const dp = ev.doc_props || [];
      const totalProps = props.length + dp.length;
      if (totalProps) {{
        const uid = 'p_' + Math.random().toString(36).slice(2,8);
        h += '<div class="toggle" onclick="var e=document.getElementById(\\'' + uid + '\\');e.classList.toggle(\\'hidden\\')"">▶ 展开属性 (' + totalProps + ')</div>';
        h += '<div id="' + uid + '" class="hidden">';
        if (props.length) {{
          const sortedProps = props.map(p => ({{
            p, s: m(p.name, kws)*3 + m(p.display, kws)*3 + (!p.name.startsWith('$')?1:0)
          }})).sort((a,b) => b.s - a.s);
          h += '<table><tr><th>属性名</th><th>显示名</th><th>类型</th><th>数据类型</th></tr>';
          for (const {{ p }} of sortedProps) {{
            h += '<tr><td>' + hl(p.name, keywords) + '</td><td>' + hl(p.display, keywords) + '</td><td>' + (p.prop_type||'') + '</td><td><span class="tag tag-data">' + (p.data_type||'') + '</span></td></tr>';
          }}
          h += '</table>';
        }}
        if (dp.length) {{
          h += '<div class="doc-note"><b>📄 埋点文档补充:</b></div>';
          h += '<table><tr><th>属性名</th><th>显示名</th><th>数据类型</th><th>说明</th></tr>';
          for (const p of dp) {{
            h += '<tr><td>' + hl(p.name, keywords) + '</td><td>' + hl(p.display, keywords) + '</td><td><span class="tag tag-data">' + (p.data_type||'') + '</span></td><td>' + hl(p.desc, keywords) + '</td></tr>';
          }}
          h += '</table>';
        }}
        h += '</div>';
      }}
      h += '</div>';
    }}
    evEl.innerHTML = h;
  }} else {{
    evEl.innerHTML = '<div class="no-result">未找到匹配的事件或属性</div>';
  }}

  // Tab2: 指标参考
  const mHits = DATA.metrics.filter(mt =>
    kws.some(k => m(mt.desc,[k]) || m(mt.biz,[k]) || m(mt.analysis,[k]) || m(mt.model,[k]))
  );
  tabs[1].innerHTML = '📊 指标参考 <span class="badge">' + mHits.length + '</span>';

  if (mHits.length) {{
    let h = '';
    for (const mt of mHits.slice(0, 20)) {{
      h += '<div class="metric"><h3>' + hl(mt.desc, keywords) + '</h3><div class="info">';
      if (mt.biz) h += '<span class="tag tag-biz">' + mt.biz + '</span>';
      if (mt.model) h += '<span class="tag tag-model">' + mt.model + '</span>';
      h += '</div>';
      if (mt.analysis) h += '<div class="analysis">' + hl(mt.analysis, keywords) + '</div>';
      if (mt.link && !mt.link.startsWith('=') && mt.link !== 'None') h += '<div style="margin-top:6px"><a href="' + mt.link + '" target="_blank">📎 在神策中查看</a></div>';
      h += '</div>';
    }}
    mtEl.innerHTML = h;
  }} else {{
    mtEl.innerHTML = '<div class="no-result">未找到匹配的指标参考</div>';
  }}
}}

// Tab 切换
document.querySelectorAll('.tab-bar button').forEach(btn => {{
  btn.addEventListener('click', () => {{
    document.querySelectorAll('.tab-bar button').forEach(b => b.classList.remove('active'));
    btn.classList.add('active');
    document.getElementById('tab-events').classList.toggle('hidden', btn.dataset.tab !== 'events');
    document.getElementById('tab-metrics').classList.toggle('hidden', btn.dataset.tab !== 'metrics');
  }});
}});

let timer;
document.getElementById('q').addEventListener('input', function() {{
  clearTimeout(timer);
  timer = setTimeout(() => search(this.value.trim()), 200);
}});
search('');
</script>
</body>
</html>"""


def main():
    print("加载神策元数据...")
    meta_events, meta_props = load_meta()
    print(f"  {len(meta_events)} 个事件, {sum(len(v) for v in meta_props.values())} 条属性")

    print("加载埋点整合文档...")
    doc_events = load_doc()
    print(f"  {len(doc_events)} 个事件")

    print("合并数据...")
    events = merge_data(meta_events, meta_props, doc_events)
    print(f"  合并后 {len(events)} 个事件")

    print("加载指标知识库...")
    metrics = load_metrics()
    print(f"  {len(metrics)} 条指标")

    print("生成 HTML...")
    with open(OUTPUT, "w", encoding="utf-8") as f:
        f.write(build_html(events, metrics))
    print(f"完成: {OUTPUT}")


if __name__ == "__main__":
    main()
