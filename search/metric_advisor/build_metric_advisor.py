"""
指标查询助手 - 业务输入想看的指标，告诉你怎么在神策里配置。
从「指标配置知识库」+ 事件元数据生成可搜索的 HTML 页面。
用法: python build_metric_advisor.py
输出: metric_advisor.html
"""
import json, os, re
import openpyxl

DIR = os.path.dirname(os.path.abspath(__file__))
META_FILE = os.path.join(DIR, "神策事件元数据.xlsx")
DOC_FILE = os.path.join(DIR, "国内OP埋点整合-更新至11.16.18.0.xlsx")
OUTPUT = os.path.join(DIR, "metric_advisor.html")


def load_metrics():
    wb = openpyxl.load_workbook(DOC_FILE)
    ws = wb["指标配置知识库"]
    metrics = []
    for i in range(3, ws.max_row + 1):
        desc = ws.cell(i, 2).value
        if not desc:
            continue
        metrics.append({
            "id": i - 2,
            "biz": str(ws.cell(i, 1).value or "").strip(),
            "desc": str(desc).strip(),
            "analysis": str(ws.cell(i, 3).value or "").strip(),
            "model": str(ws.cell(i, 4).value or "").strip(),
            "link": str(ws.cell(i, 5).value or "").strip(),
        })
    return metrics


def load_event_index():
    """加载事件名→显示名映射，用于在分析过程中高亮事件引用"""
    wb = openpyxl.load_workbook(META_FILE, read_only=True)
    idx = {}
    for row in wb["事件列表"].iter_rows(min_row=2, values_only=True):
        if row[0]:
            idx[row[0]] = row[1] or row[0]
    return idx


def build_html(metrics, event_index):
    # 提取所有业务场景
    bizs = sorted(set(m["biz"] for m in metrics if m["biz"]))
    # 提取所有分析模型
    models = sorted(set(m["model"] for m in metrics if m["model"]))

    data = json.dumps({
        "metrics": metrics,
        "bizs": bizs,
        "models": models,
        "eventIndex": event_index,
    }, ensure_ascii=False)

    return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>指标查询助手</title>
<style>
* {{ margin:0; padding:0; box-sizing:border-box; }}
body {{ font-family:-apple-system,"PingFang SC","Microsoft YaHei",sans-serif; background:#f0f2f5; min-height:100vh; }}
.header {{ background:linear-gradient(135deg,#667eea 0%,#764ba2 100%); color:#fff; padding:32px 20px 24px; text-align:center; }}
.header h1 {{ font-size:24px; margin-bottom:8px; }}
.header p {{ font-size:14px; opacity:.85; }}
.container {{ max-width:960px; margin:0 auto; padding:16px; }}
.search-wrap {{ position:sticky; top:0; z-index:10; background:#f0f2f5; padding:12px 0; }}
.search-box {{ display:flex; gap:8px; }}
.search-box input {{ flex:1; padding:12px 16px; font-size:15px; border:2px solid #e0e0e0; border-radius:10px; outline:none; background:#fff; }}
.search-box input:focus {{ border-color:#667eea; }}
.search-box input::placeholder {{ color:#bbb; }}
.filters {{ display:flex; gap:8px; margin-top:10px; flex-wrap:wrap; align-items:center; }}
.filter-label {{ font-size:13px; color:#888; }}
.chip {{ display:inline-block; padding:4px 14px; border-radius:16px; border:1.5px solid #ddd; background:#fff; cursor:pointer; font-size:13px; color:#666; transition:all .15s; user-select:none; }}
.chip:hover {{ border-color:#667eea; color:#667eea; }}
.chip.active {{ background:#667eea; color:#fff; border-color:#667eea; }}
.stats {{ text-align:center; color:#999; font-size:13px; margin:12px 0 4px; }}
.card {{ background:#fff; border-radius:12px; padding:20px; margin-bottom:14px; box-shadow:0 1px 4px rgba(0,0,0,.06); border-left:4px solid #667eea; transition:box-shadow .2s; }}
.card:hover {{ box-shadow:0 4px 16px rgba(0,0,0,.1); }}
.card-head {{ display:flex; justify-content:space-between; align-items:flex-start; gap:12px; margin-bottom:10px; }}
.card-q {{ font-size:15px; font-weight:600; color:#333; line-height:1.5; flex:1; }}
.card-q .hl {{ background:#fff3cd; padding:0 2px; border-radius:2px; }}
.tag {{ display:inline-block; padding:2px 10px; border-radius:12px; font-size:12px; white-space:nowrap; }}
.tag-biz {{ background:#fef3e0; color:#e65100; }}
.tag-model {{ background:#e8f0fe; color:#1a73e8; }}
.analysis {{ margin-top:12px; }}
.analysis-title {{ font-size:13px; font-weight:600; color:#667eea; margin-bottom:6px; cursor:pointer; user-select:none; }}
.analysis-title:hover {{ text-decoration:underline; }}
.analysis-body {{ font-size:13.5px; color:#444; line-height:1.8; white-space:pre-wrap; background:#fafbfc; padding:14px; border-radius:8px; border:1px solid #f0f0f0; }}
.analysis-body .step {{ color:#667eea; font-weight:600; }}
.link-row {{ margin-top:10px; }}
.link-row a {{ color:#667eea; font-size:13px; text-decoration:none; }}
.link-row a:hover {{ text-decoration:underline; }}
.no-result {{ text-align:center; color:#bbb; padding:60px 20px; font-size:15px; }}
.no-result .emoji {{ font-size:48px; margin-bottom:12px; }}
.tips {{ max-width:960px; margin:0 auto; padding:0 16px; }}
.tip-grid {{ display:grid; grid-template-columns:repeat(auto-fill,minmax(280px,1fr)); gap:10px; margin-top:12px; }}
.tip-card {{ background:#fff; border-radius:10px; padding:14px; cursor:pointer; border:1.5px solid #eee; transition:all .15s; }}
.tip-card:hover {{ border-color:#667eea; transform:translateY(-1px); }}
.tip-card .tip-q {{ font-size:13px; color:#333; }}
.tip-card .tip-meta {{ font-size:12px; color:#999; margin-top:6px; }}
</style>
</head>
<body>
<div class="header">
  <h1>📊 指标查询</h1>
</div>
<div class="container">
  <div class="search-wrap">
    <div class="search-box">
      <input id="q" type="text" placeholder="例如：播放渗透率、会员转化率、新用户留存、搜索播歌转化..." autofocus>
    </div>
    <div class="filters">
      <span class="filter-label">场景:</span>
      <div id="biz-chips"></div>
      <span class="filter-label" style="margin-left:12px">模型:</span>
      <div id="model-chips"></div>
    </div>
  </div>
  <div class="stats" id="stats"></div>
  <div id="results"></div>
</div>
<div class="tips" id="tips-section">
  <div style="color:#999;font-size:13px;margin-top:8px;">💡 试试这些问题：</div>
  <div class="tip-grid" id="tip-grid"></div>
</div>

<script>
const DATA = {data};
let activeBiz = null, activeModel = null;

// 渲染筛选 chips
function renderChips() {{
  const bEl = document.getElementById('biz-chips');
  const mEl = document.getElementById('model-chips');
  const icons = {{'播放':'🎵','通用':'📊','会员':'💎','场景功能':'⚙️','广告':'📢','活动':'🎉'}};
  bEl.innerHTML = DATA.bizs.map(b =>
    '<span class="chip" data-biz="'+b+'">'+(icons[b]||'📌')+' '+b+'</span>'
  ).join('');
  // 简化模型名
  const short = s => s.replace(/（.*?）/g,'');
  const seen = new Set();
  const uniq = DATA.models.filter(m => {{ const k=short(m); if(seen.has(k)) return false; seen.add(k); return true; }});
  mEl.innerHTML = uniq.map(m =>
    '<span class="chip" data-model="'+m+'">'+short(m)+'</span>'
  ).join('');
}}
renderChips();

// chip 点击
document.getElementById('biz-chips').addEventListener('click', e => {{
  const c = e.target.closest('.chip'); if(!c) return;
  const v = c.dataset.biz;
  activeBiz = activeBiz===v ? null : v;
  document.querySelectorAll('#biz-chips .chip').forEach(x => x.classList.toggle('active', x.dataset.biz===activeBiz));
  doSearch();
}});
document.getElementById('model-chips').addEventListener('click', e => {{
  const c = e.target.closest('.chip'); if(!c) return;
  const v = c.dataset.model;
  activeModel = activeModel===v ? null : v;
  document.querySelectorAll('#model-chips .chip').forEach(x => x.classList.toggle('active', x.dataset.model===activeModel));
  doSearch();
}});

// 搜索词典
const DICT = ['曝光','点击','播放','收藏','分享','下载','搜索','登录','注册','支付','购买',
  '退出','启动','访问','浏览','关注','评论','弹窗','推送','跳转',
  '渗透','留存','转化','活跃','新增','回访','时长','次数','人数','频次',
  '歌曲','歌单','专辑','会员','广告','视频','直播','栏目','页面','按钮','横幅','入口',
  '率','量','数','比','值','均值','总量','日均','漏斗','分布','路径','间隔',
  '新用户','老用户','付费','免费','首页','推荐','banner'];

function tokenize(input) {{
  const tokens = input.trim().toLowerCase().split(/\\s+/).filter(Boolean);
  const all = [];
  for (const t of tokens) {{
    // 尝试拆分复合词
    let parts = [], i = 0, w = t;
    while (i < w.length) {{
      let best = '';
      for (const d of DICT) if (w.substring(i).startsWith(d) && d.length > best.length) best = d;
      if (best) {{ parts.push(best); i += best.length; }} else i++;
    }}
    if (parts.length > 1) all.push(...parts); else all.push(t);
  }}
  return [...new Set(all)];
}}

function hl(text, kws) {{
  if (!kws.length || !text) return String(text||'');
  const re = new RegExp('('+kws.map(k=>k.replace(/[.*+?^${{}}()|[\\]\\\\]/g,'\\\\$&')).join('|')+')','gi');
  return String(text).replace(re,'<span class="hl">$1</span>');
}}

function matchScore(mt, kws) {{
  if (!kws.length) return 1; // no query = show all
  const m = (s,w) => {{ if(!s) return 0; const l=s.toLowerCase(); let c=0; for(const k of w) if(l.includes(k)) c++; return c; }};
  let s = 0;
  s += m(mt.desc, kws) * 10;
  s += m(mt.model, kws) * 5;
  s += m(mt.biz, kws) * 3;
  s += m(mt.analysis, kws) * 2;
  return s;
}}

function formatAnalysis(text, kws) {{
  if (!text) return '';
  // 高亮步骤编号
  let s = hl(text, kws);
  s = s.replace(/(\\d+\\.\\s*[^：:]+[：:])/g, '<span class="step">$1</span>');
  // 高亮 - 开头的配置项
  s = s.replace(/(-\\s*(?:事件|分析指标|筛选条件?|分组|维度分组|窗口期|分桶区间|初始行为|后续行为|用户筛选|观察重点|口径)[：:])/g, '<span class="step">$1</span>');
  return s;
}}

function renderResults(hits, kws) {{
  if (!hits.length) return '<div class="no-result"><div class="emoji">🤔</div>没有找到匹配的指标配置<br>试试换个关键词，或点击上方场景/模型筛选</div>';
  let h = '';
  for (const mt of hits) {{
    const isLink = mt.link && !mt.link.startsWith('=') && mt.link !== 'None' && mt.link.startsWith('http');
    h += '<div class="card">';
    h += '<div class="card-head"><div class="card-q">💬 '+hl(mt.desc,kws)+'</div><div>';
    if (mt.biz) h += '<span class="tag tag-biz">'+mt.biz+'</span> ';
    if (mt.model) h += '<span class="tag tag-model">'+mt.model+'</span>';
    h += '</div></div>';
    if (mt.analysis) {{
      const uid = 'a_'+mt.id;
      h += '<div class="analysis">';
      h += '<div class="analysis-title" onclick="var e=document.getElementById(\\''+uid+'\\');e.style.display=e.style.display===\\'none\\'?\\'block\\':\\'none\\'">📝 分析思路与配置步骤 ▾</div>';
      h += '<div class="analysis-body" id="'+uid+'">'+formatAnalysis(mt.analysis,kws)+'</div>';
      h += '</div>';
    }}
    if (isLink) h += '<div class="link-row"><a href="'+mt.link+'" target="_blank">🔗 在神策中直接查看该指标</a></div>';
    h += '</div>';
  }}
  return h;
}}

function doSearch() {{
  const raw = document.getElementById('q').value.trim();
  const kws = raw ? tokenize(raw) : [];
  let hits = [];
  for (const mt of DATA.metrics) {{
    if (activeBiz && mt.biz !== activeBiz) continue;
    if (activeModel && !mt.model.includes(activeModel.replace(/（.*?）/g,''))) continue;
    const s = matchScore(mt, kws);
    if (s > 0) hits.push({{mt, s}});
  }}
  hits.sort((a,b) => b.s - a.s);
  const list = hits.map(h => h.mt);

  document.getElementById('stats').textContent = list.length ? '找到 '+list.length+' 条相关指标配置' : '';
  document.getElementById('results').innerHTML = renderResults(list, kws);
  document.getElementById('tips-section').style.display = (raw || activeBiz || activeModel) ? 'none' : 'block';
}}

// 推荐问题
function renderTips() {{
  const samples = DATA.metrics.filter(m=>m.desc.length<50).slice(0,9);
  const el = document.getElementById('tip-grid');
  el.innerHTML = samples.map(m =>
    '<div class="tip-card" onclick="document.getElementById(\\'q\\').value=\\''+m.desc.replace(/'/g,"\\\\'")+'\\';;doSearch()"><div class="tip-q">'+m.desc+'</div><div class="tip-meta">'+m.biz+' · '+m.model+'</div></div>'
  ).join('');
}}
renderTips();

let timer;
document.getElementById('q').addEventListener('input', function() {{
  clearTimeout(timer);
  timer = setTimeout(doSearch, 200);
}});
doSearch();
</script>
</body>
</html>"""


def main():
    print("加载指标知识库...")
    metrics = load_metrics()
    print(f"  {len(metrics)} 条指标")

    print("加载事件索引...")
    event_index = load_event_index()
    print(f"  {len(event_index)} 个事件")

    print("生成 HTML...")
    html = build_html(metrics, event_index)
    with open(OUTPUT, "w", encoding="utf-8") as f:
        f.write(html)
    print(f"完成: {OUTPUT}")


if __name__ == "__main__":
    main()
