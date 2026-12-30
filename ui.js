/* 页面交互: "按布号查产量" 与 "按交期算管数" 共用数据、CF 匹配和成品系数 */
(function(){
"use strict";
var C = window.FabricCalc, DAY = C.DAY;
function $(id){ return document.getElementById(id); }
var out = $("out"), D = window.FABRIC_DATA;
if(!D || !D.rows){ out.innerHTML = '<div class="empty"><div class="big">数据加载失败</div>请确认 data.js 与本页在同一目录</div>'; return; }

/* ---------- 公共 ---------- */
var rows = D.rows, fabrics = C.groupByFabric(rows), names = Object.keys(fabrics).sort();
var CF = window.CF_TABLE || [], hasCf = CF.length > 0, cfCache = {};
function cfOf(f){ return f in cfCache ? cfCache[f] : (cfCache[f] = C.cfOf(CF, f)); }
function esc(s){ return String(s).replace(/[&<>"']/g, function(c){ return "&#" + c.charCodeAt(0) + ";"; }); }
function intFmt(v){ return Math.round(v).toLocaleString("en-US"); }
function dec(v){ return v.toLocaleString("en-US", {maximumFractionDigits:1}); }
function f1(v){ return v == null ? "—" : Number(v).toFixed(1); }
/* 每次打开/刷新都从空白开始: 清掉上次记住的内容; 刷新时同时清掉地址里的查询条件。
   别人发来的分享链接(首次打开)仍然有效。 */
["fl_plan","fl_params","fl_ov","fl_yield","fl_recent","fl_mode"].forEach(function(k){ try{ localStorage.removeItem(k); }catch(e){} });
try{ if(performance.getEntriesByType("navigation")[0].type === "reload") history.replaceState(null, "", location.pathname + location.search); }catch(e){}
function load(key){ try{ return JSON.parse(localStorage.getItem(key)); }catch(e){ return null; } }
function save(key, v){ try{ localStorage.setItem(key, JSON.stringify(v)); }catch(e){} }
function hl(text, term){
  var i = String(text).toLowerCase().indexOf(term);
  if(i < 0 || !term) return esc(text);
  return esc(text.slice(0, i)) + "<mark>" + esc(text.slice(i, i + term.length)) + "</mark>" + esc(text.slice(i + term.length));
}
function copy(button, text){
  var label = button.textContent;
  function done(msg){ button.textContent = msg; setTimeout(function(){ button.textContent = label; }, 1500); }
  if(!navigator.clipboard) return done("无法复制");
  navigator.clipboard.writeText(text).then(function(){ done("已复制"); }, function(){ done("无法复制"); });
}

/* 成品系数: 两个功能共用一个值 */
var yieldText = String(load("fl_yield") || C.DEFAULT_YIELD);
function yieldValue(){ return C.validYield(yieldText); }
function setYield(text, from){
  yieldText = text; save("fl_yield", text);
  ["yield", "pY_"].forEach(function(id){ if($(id) !== from) $(id).value = text; });
}

/* ---------- 按布号查产量 ---------- */
var PAGE = 12, shown = PAGE, sortKey = "shade", params = null;
var q = $("q"), tubesEl = $("tubes"), loadEl = $("load");
function norm(s){ return String(s).replace(/\s+/g, "").toLowerCase(); }
function listOf(name, term){   // 布号命中显示全部色号, 否则只显示命中的色号/颜色
  if(norm(name).indexOf(term) >= 0) return fabrics[name].slice();
  return fabrics[name].filter(function(r){ return norm(r.shade).indexOf(term) >= 0 || norm(r.color).indexOf(term) >= 0; });
}
function num(label, v, extra, cls){
  return '<div class="num ' + (cls || "") + (v == null ? " na" : "") + '"><span class="lbl">' + label + '</span>' + f1(v) + (extra || "") + '</div>';
}
function note(way, n){ return (way === "P80" || way === "人工" ? '<i class="tag">' + way + '</i>' : "") + (n != null ? "<small>" + n + " 样本</small>" : ""); }
function output(r){
  var kg = C.dailyOutput(params.t, params.l, r.rounds, params.y), cf = cfOf(r.fabric);
  return {kg:kg, m:cf ? C.whole(kg * cf) : null};
}
function rowHtml(r, term){
  var h = '<div class="row"><div class="shade">' + hl(r.shade, term) + '</div><div class="color">' + hl(r.color, term) + '</div>' +
    num("D060(小时)", r.d060, note(r.w060, r.n060)) + num("D070(小时)", r.d070, note(r.w070, r.n070)) +
    num("总耗时(小时)", r.total, "", "total") +
    '<div class="num rounds"><span class="lbl">预计轮数</span><b>' + f1(r.rounds) + '</b></div>';
  if(params){
    var o = output(r);
    h += '<div class="num outk' + (o.m == null ? " solo" : "") + '"><span class="lbl">日产成品(KG)</span><b>' + intFmt(o.kg) + '</b></div>';
    if(hasCf) h += o.m == null ? '<div class="num outm na" title="该布号未配置 KG→M 系数">—</div>'
                               : '<div class="num outm"><span class="lbl">日产成品(M)</span>' + intFmt(o.m) + '</div>';
  }
  return h + '</div>';
}
function groupHtml(name, term){
  var list = listOf(name, term), cf = cfOf(name);
  if(sortKey !== "shade") list.sort(function(a, b){ return sortKey === "rounds" ? b.rounds - a.rounds : a.total - b.total; });
  return '<section class="group"><div class="ghead"><div class="fabric">' + hl(name, term) + '</div><div class="gmeta">' + list.length + ' 个色号' +
    (params && hasCf ? (cf ? ' · <em>系数 ' + cf + '</em>' : ' · 无换算系数') : '') +
    '</div><button class="copy" data-copy="' + esc(name) + '">复制</button></div>' +
    '<div class="cols"><span>色号</span><span>颜色</span><span>D060(小时)</span><span>D070(小时)</span><span>总耗时(小时)</span><span>预计轮数</span>' +
    (params ? '<span>日产成品(KG)</span>' + (hasCf ? '<span>日产成品(M)</span>' : '') : '') + '</div>' +
    list.map(function(r){ return rowHtml(r, term); }).join("") + '</section>';
}
function copyText(name){
  var lines = ["布号 " + name].concat(listOf(name, norm(q.value)).map(function(r){
    var t = r.shade + " " + r.color + "：总耗时 " + f1(r.total) + " 小时，轮数 " + f1(r.rounds);
    if(params){ var o = output(r); t += "，日产成品 " + intFmt(o.kg) + " KG" + (o.m != null ? " / " + intFmt(o.m) + " M" : ""); }
    return t;
  }));
  if(params) lines.push("（排产 " + params.t + " 管 × " + params.l + " KG/管 × 成品系数 " + params.y + "）");
  return lines.join("\n");
}
function syncParams(){
  var t = C.positive(tubesEl.value), l = C.positive(loadEl.value), y = yieldValue();
  params = t && l && y ? {t:t, l:l, y:y} : null;
  $("reset").classList.toggle("on", !!(tubesEl.value || loadEl.value) || y !== C.DEFAULT_YIELD);
  out.classList.toggle("calc", !!params);
  out.classList.toggle("cfm", !!params && hasCf);
  var p = $("pnote");
  if(!y) p.textContent = "成品系数请填 0～1 之间的数，如 0.9";
  else if(tubesEl.value.trim() && !t || loadEl.value.trim() && !l) p.textContent = "请输入大于 0 的数字（不要用点作千分位）";
  else if(params) p.innerHTML = "每轮落胚 <b>" + dec(t * l) + " KG</b> × 预计轮数 × " + y + " = 日产成品";
  else if(t) p.textContent = "再填写单管负载（落胚数），即可显示日产成品";
  else if(l) p.textContent = "再填写排产管数，即可显示日产成品";
  else p.textContent = "";
  save("fl_params", {t:tubesEl.value, l:loadEl.value});
}
function setHash(){
  var hp = [];
  if(!document.body.classList.contains("rev")){
    if(q.value.trim()) hp.push("q=" + encodeURIComponent(q.value.trim()));
    if(tubesEl.value.trim()) hp.push("t=" + encodeURIComponent(tubesEl.value.trim()));
    if(loadEl.value.trim()) hp.push("l=" + encodeURIComponent(loadEl.value.trim()));
    if(yieldValue() && yieldValue() !== C.DEFAULT_YIELD) hp.push("y=" + yieldValue());
  }
  try{ history.replaceState(null, "", hp.length ? "#" + hp.join("&") : location.pathname + location.search); }catch(e){}
}
function recent(){ return load("fl_recent") || []; }
function render(){
  var term = norm(q.value), tools = $("tools");
  $("clear").classList.toggle("on", !!q.value);
  syncParams(); setHash();
  if(!term){
    tools.hidden = true;
    var last = recent(), chips = (last.length ? last : names.slice(0, 6)).map(function(n){ return '<button class="chip" data-n="' + esc(n) + '">' + esc(n) + '</button>'; }).join("");
    out.innerHTML = '<div class="empty"><div class="big">开始查询</div>输入布号、色号或颜色的一部分即可' + (last.length ? "<br>最近搜索：" : "") + '<div class="chips">' + chips + '</div></div>';
    return;
  }
  var hit = names.filter(function(n){ return listOf(n, term).length > 0; });
  if(!hit.length){
    tools.hidden = true;
    out.innerHTML = '<div class="empty"><div class="big">没有找到“' + esc(q.value.trim()) + '”</div>请检查输入，或少输入几位再试</div>';
    return;
  }
  tools.hidden = false;
  $("count").textContent = "找到 " + hit.length + " 个布号 · " + hit.reduce(function(s, n){ return s + listOf(n, term).length; }, 0) + " 个色号";
  var html = hit.slice(0, shown).map(function(n){ return groupHtml(n, term); }).join("");
  if(hit.length > shown) html += '<button class="more" id="more">显示更多（还有 ' + (hit.length - shown) + ' 个布号）</button>';
  out.innerHTML = html;
}

/* ---------- 按交期算管数 ---------- */
var ids = ["pF", "pC", "pQ", "pU", "pW", "pP", "pD"];
var OV = load("fl_ov") || {d:{}}, SEL = {}, KEYS = [], BV = "", BMSG = "", planText = "", hits = [], at = 0;
function today(){ var d = new Date(); return Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()); }
function iso(t){ return new Date(t).toISOString().slice(0, 10); }
function md(t){ var d = new Date(t); return (d.getUTCMonth() + 1) + "月" + d.getUTCDate() + "日"; }
function span(a, b){ return b < a ? "—" : a === b ? md(a) : md(a) + " – " + md(b); }
function fab(){ var v = $("pF").value.trim().toUpperCase(); return names.filter(function(n){ return n.toUpperCase() === v; })[0]; }
function say(msg){ planText = ""; $("pG").hidden = true; $("pR").innerHTML = '<div class="warn">' + msg + '</div>'; }

function hide(){ $("pS").hidden = true; $("pF").setAttribute("aria-expanded", "false"); }
function mark(){ [].forEach.call($("pS").children, function(e, i){ e.classList.toggle("on", i === at); if(i === at) e.scrollIntoView({block:"nearest"}); }); }
function suggest(all){
  var t = all ? "" : $("pF").value.replace(/\s+/g, "").toLowerCase();
  hits = names.filter(function(n){ return n.toLowerCase().indexOf(t) >= 0; }); at = 0;
  $("pS").innerHTML = hits.length ? hits.map(function(n){
    return '<div role="option" data-n="' + esc(n) + '"><span>' + hl(n, t) + '</span><small>' + fabrics[n].length + ' 个色号</small></div>';
  }).join("") : '<div><small>没有匹配的布号，请少输入几位</small></div>';
  $("pS").hidden = false; $("pS").scrollTop = 0; $("pF").setAttribute("aria-expanded", "true"); mark();
}
function pick(n){ $("pF").value = n; hide(); colors(); calc(); $("pC").focus(); }
function colors(keep){
  var l = fabrics[fab()] || [];
  $("pC").innerHTML = l.length ? l.map(function(r, i){ return '<option value="' + i + '">' + esc(r.shade + "  " + r.color) + '</option>'; }).join("") : '<option value="">请先选择布号</option>';
  if(keep && l[keep]) $("pC").value = keep;
}
function kpi(label, value, unit){ return '<div><span>' + label + '</span><b>' + value + (unit ? '<i>' + unit + '</i>' : '') + '</b></div>'; }

/* 排程表单元格: 数量(进度%); show=false 时留空 (手机端连标题一起隐藏) */
function cell(cls, label, v, p, show){
  return '<td class="' + cls + '"' + (show ? ' data-l="' + label + '">' + intFmt(v) + '<wbr><em>(' + p + '%)</em>' : '>') + '</td>';
}

/* dyed: 之前的日期染色累计已到 100%, 本行不再显示 */
function planRow(x, r, dyed){
  var day = md(x.time) + '<small>周' + "日一二三四五六"[new Date(x.time).getUTCDay()] + '</small>';
  var tail = cell("g2", "染色累计(KG)", x.cum, x.pct, !dyed) + cell("g3", "可走货(KG)", x.ship, x.shipPct, x.ship > 0) + '</tr>';
  if(x.type === "qa")
    return '<tr class="qa"><td class="ck"></td><td class="dt">' + day + '</td><td class="st">' + (x.out ? "出货" : "后整+QA收尾") + '</td><td class="rd">—</td><td class="g1" data-l="当日 KG">—</td>' + tail;
  var k = x.key, T = x.tubes;
  return '<tr' + (x.edited ? ' class="ed"' : '') + '><td class="ck"><input type="checkbox" data-c="' + k + '"' + (SEL[k] ? " checked" : "") + ' aria-label="选择' + md(x.time) + '"></td>' +
    '<td class="dt">' + day + '</td><td class="st"><button type="button" data-k="' + k + '" data-v="' + Math.max(0, T - 1) + '">−</button>' +
    '<input type="number" min="0" inputmode="numeric" data-d="' + k + '" value="' + T + '"><button type="button" data-k="' + k + '" data-v="' + (T + 1) + '">+</button></td>' +
    '<td class="rd">' + dec(r.rounds) + '</td><td class="g1" data-l="当日 KG">' + intFmt(x.get) + (x.partial ? '<small>收尾</small>' : '') + '</td>' + tail;
}

function calc(){
  [].forEach.call(document.querySelectorAll(".xb"), function(b){ b.hidden = !$(b.dataset.f).value; });
  var s = {v:5}; ids.forEach(function(i){ s[i] = $(i).value; }); save("fl_plan", s);
  var n = fab(), r = n && fabrics[n][$("pC").value], y = yieldValue();
  var qty = C.positive(s.pQ), w = C.positive(s.pW), p = C.parseNum(s.pP);
  var c = n && cfOf(n), noCf = !!n && s.pU === "M" && !c, m = $("pM");
  m.hidden = !noCf;
  m.textContent = noCf ? "⚠ 布号 " + n + " 没有 CF 换算系数，不能按 M 计算，请改选 KG" : "";
  if(noCf) return say(m.textContent);
  if(!r) return say(s.pF && !n ? "请从布号下拉列表中点选确认" : "选择布号和颜色，即可计算需要的染机管数");
  if(!y) return say("成品系数请填 0～1 之间的数，如 0.9");
  if(!(qty && w && s.pD && p >= 0)) return say("请填写待染成品数、单管负载、后整+QA天数和交货日期（数字不要用点作千分位）");
  var now = today(), due = Date.parse(s.pD);
  if(due < now) return say("交货日期早于今天，请重新选择交货日期");
  if(!(r.rounds > 0)) return say("该色号的预计轮数为 0 或缺失，无法计算");

  if(OV.sig !== n + "|" + r.shade){ OV = {sig:n + "|" + r.shade, d:{}}; SEL = {}; }
  var qtyKg = s.pU === "M" ? qty / c : qty;
  var R = C.plan({qtyKg:qtyKg, load:w, rounds:r.rounds, qa:p, today:now, due:due, "yield":y, overrides:OV.d});
  /* 以下描述一律按实际排产(含手工调整的管数)汇总, 0 管的日期不算开机 */
  var dye = R.rows.filter(function(x){ return x.type === "dye"; });
  var on = dye.filter(function(x){ return x.tubes > 0; }), has = on.length > 0;
  var start = has ? on[0].time : now, end = has ? on[on.length - 1].time : now;
  var days = on.length, idle = dye.length - days, avg = days ? R.rows[dye.length - 1].cum / days : 0;
  var tn = on.map(function(x){ return x.tubes; }), lo = Math.min.apply(null, tn), hi = Math.max.apply(null, tn);
  var tubesText = !has ? "—" : lo === hi ? String(lo) : lo + "–" + hi;
  var first = R.rows.filter(function(x){ return x.ship > 0; })[0];
  var latest = due - ((end - start) / DAY + 1 + R.P) * DAY;
  var verdict = !R.full ? "按当前排产 200 天内无法完成，请增加管数" :
    R.late > 0 ? "较要求交期（" + md(due) + "）延误 " + R.late + " 天" :
    R.late < 0 ? "较要求交期（" + md(due) + "）提前 " + (-R.late) + " 天" : "与要求交期（" + md(due) + "）一致";
  var tailDays = R.P, qaEnd = R.lastDye + tailDays * DAY, qaSpan = span(start, qaEnd), tailSpan = span(R.lastDye + DAY, qaEnd);
  var summary = R.full ? span(start, end) + " 染色生产（开机 " + days + " 天），后整+QA 随染随做，" + md(qaEnd) + " 全部完成，预计 " + md(R.shipDate) + " 可全数交货，" + verdict : verdict;

  /* 上方时间线与下方排程取自同一结果 */
  var head = '<div class="kpis">' + kpi("排产管数（理论最少 " + (R.min || "—") + " 管）", tubesText, "管/天") +
    kpi("实际日均投胚量", days ? intFmt(avg) : "—", "KG/天") +
    kpi("待染胚布（成品÷" + y + "）", intFmt(R.kg), "KG · " + R.need + " 管次") + '</div>';
  var copyBtn = '<button type="button" class="act cpy" id="pY">复制计划</button>';
  if(!R.available) head += '<p class="warn">扣除后整+QA后已没有染色时间，请调整交货日期。下面按计划管数正推最早交期。</p>';
  head += R.full && R.available
    ? '<div class="tl"><div><span>染色开机 ' + days + ' 天（交期内可用 ' + R.available + ' 天）</span><b>' + span(start, end) + '</b></div>' +
      '<div><span>后整+QA 随染随做' + (tailDays ? '（染完后收尾 ' + tailDays + ' 天）' : '') + '</span><b>' + qaSpan + '</b></div><div><span>要求交货</span><b>' + md(due) + '</b></div>' + copyBtn + '</div>'
    : copyBtn;
  $("pR").innerHTML = head;

  KEYS = R.rows.filter(function(x){ return x.type === "dye"; }).map(function(x){ return x.key; });
  var nsel = KEYS.filter(function(k){ return SEL[k]; }).length, allSel = KEYS.every(function(k){ return SEL[k]; });
  var box = $("pO").querySelector(".scroll"), top = box ? box.scrollTop : 0;
  var a = document.activeElement, focusKey = a && a.getAttribute && a.getAttribute("data-d");
  var msg = BMSG; BMSG = "";
  $("pG").hidden = false;
  $("pO").innerHTML = '<div class="vd' + (R.late > 0 || !R.full ? " bad" : "") + '">' +
    summary + '</div>' +
    (R.full ? '<div class="facts"><span>开机日均投胚量 <b>' + intFmt(avg) + ' KG</b></span>' +
      (idle ? '<span>期间未排产 <b>' + idle + ' 天</b></span>' : '') +
      (first ? '<span>首批可走货 <b>' + md(first.time) + '</b></span>' : '') +
      (tailDays ? '<span>后整+QA收尾 <b>' + tailSpan + '</b></span>' : '') +
      '<span>最晚开染日 <b>' + (latest < now ? "已错过" : md(latest)) + '</b></span></div>' : "") +
    '<div class="plh"><h4>逐日生产计划</h4><small>每管每天 ' + dec(r.rounds) + ' 轮；管数可单改或多选批量改。可走货：染色期间出缸后第 ' + (R.P + 1) + ' 天可走；染完后余量分 ' + R.P + ' 天平均完成，再走货 1 天（成品系数 ' + y + '）</small></div>' +
    '<div class="bt"><span>已选 <b>' + nsel + '</b> 天，设为</span><input id="pB" type="number" min="0" inputmode="numeric" placeholder="如 2" value="' + esc(BV) + '" aria-label="批量管数"><span>管</span>' +
    '<button type="button" class="act" data-a="apply">应用</button><span class="sep"></span><button type="button" class="act" data-a="none">取消选择</button>' +
    '<button type="button" class="act" data-a="reset" title="清除所有单独调整，回到默认管数">恢复默认</button>' + (msg ? '<span class="bh">' + esc(msg) + '</span>' : '') + '</div>' +
    '<div class="scroll"><table><colgroup><col style="width:5%"><col style="width:19%"><col style="width:23%"><col style="width:7%"><col style="width:12%"><col style="width:17%"><col style="width:17%"></colgroup>' +
    '<tr class="th"><th class="ck"><input type="checkbox" data-c="all"' + (allSel ? " checked" : "") + ' aria-label="全选"></th><th class="dt">日期</th><th class="st">管数</th><th class="rd">轮数</th>' +
    '<th class="g1">当日<span>(KG)</span></th><th class="g2">染色累计<span>(KG)</span></th><th class="g3">可走货<span>(KG)</span></th></tr>' +
    R.rows.map(function(x, i){ return planRow(x, r, i > 0 && R.rows[i - 1].pct >= 100); }).join("") + '</table></div>';
  var nb = $("pO").querySelector(".scroll"); if(nb) nb.scrollTop = top;
  if(focusKey){ var f = $("pO").querySelector('[data-d="' + focusKey + '"]'); if(f) f.focus(); }

  planText = "布号 " + n + " " + r.shade + " " + r.color + "\n成品 " + dec(qty) + " " + s.pU + "，胚布 " + intFmt(R.kg) + " KG（" + w + " KG/管，成品系数 " + y + "）\n" +
    summary + (R.full ? "\n排产 " + tubesText + " 管/天，开机日均投胚 " + intFmt(avg) + " KG" + (first ? "，首批可走货 " + md(first.time) : "") : "") +
    R.rows.map(function(x){
      return "\n" + md(x.time) + (x.type === "qa" ? (x.out ? " 出货" : " 后整+QA收尾") : " " + x.tubes + "管 " + dec(r.rounds) + "轮 " + intFmt(x.get) + "KG") + " 可走货 " + intFmt(x.ship) + "KG";
    }).join("");
}

/* ---------- 事件与启动 ---------- */
function mode(m, remember){
  document.body.classList.toggle("rev", m === "rev");
  [].forEach.call($("modes").children, function(b){ b.classList.toggle("on", b.dataset.m === m); });
  if(remember) try{ localStorage.setItem("fl_mode", m); }catch(e){}
}
function refresh(){ render(); calc(); }

q.addEventListener("input", function(){ shown = PAGE; render(); });
q.addEventListener("change", function(){
  var v = q.value.trim(); if(!v || !out.querySelector(".group")) return;
  save("fl_recent", [v].concat(recent().filter(function(x){ return x !== v; })).slice(0, 6));
});
q.addEventListener("keydown", function(e){ if(e.key === "Enter") q.blur(); if(e.key === "Escape") $("clear").click(); });
$("clear").onclick = function(){ q.value = ""; shown = PAGE; render(); q.focus(); };
[tubesEl, loadEl, $("yield")].forEach(function(el){
  el.addEventListener("input", function(){
    el.value = el.value.replace(/[^\d.,]/g, "");
    if(el.id === "yield") setYield(el.value, el);
    refresh();
  });
  el.addEventListener("keydown", function(e){ if(e.key === "Enter") el.blur(); });
});
$("reset").onclick = function(){ tubesEl.value = ""; loadEl.value = ""; setYield(String(C.DEFAULT_YIELD)); refresh(); tubesEl.focus(); };
out.addEventListener("click", function(e){
  var chip = e.target.closest(".chip"), btn = e.target.closest(".copy");
  if(chip){ q.value = chip.dataset.n; shown = PAGE; render(); window.scrollTo({top:0, behavior:"smooth"}); }
  if(btn) copy(btn, copyText(btn.dataset.copy));
  if(e.target.id === "more"){ shown += PAGE; render(); }
});
$("sort").onclick = function(e){
  var b = e.target.closest("button"); if(!b) return;
  sortKey = b.dataset.k;
  [].forEach.call(this.children, function(x){ x.classList.toggle("on", x === b); });
  render();
};
document.addEventListener("keydown", function(e){
  if(e.key === "/" && !document.body.classList.contains("rev") && !/INPUT|TEXTAREA|SELECT/.test(document.activeElement.tagName)){ e.preventDefault(); q.focus(); q.select(); }
});
window.addEventListener("scroll", function(){ $("top").hidden = window.scrollY < 600; }, {passive:true});
$("top").onclick = function(){ window.scrollTo({top:0, behavior:"smooth"}); };
$("modes").onclick = function(e){ if(e.target.dataset.m != null){ mode(e.target.dataset.m, true); refresh(); } };

ids.forEach(function(i){ $(i).addEventListener("input", function(){ if(i === "pF") colors(); calc(); }); });
$("pY_").addEventListener("input", function(){ setYield(this.value, this); refresh(); });
$("pF").addEventListener("focus", function(){ this.select(); suggest(!!fab()); });
$("pF").addEventListener("input", function(){ suggest(); });
$("pF").addEventListener("click", function(){ if($("pS").hidden) suggest(!!fab()); });
$("pF").addEventListener("blur", hide);
$("pF").addEventListener("keydown", function(e){
  if(e.key === "Escape") return hide();
  if($("pS").hidden || !hits.length) return;
  if(e.key === "ArrowDown" || e.key === "ArrowUp"){ e.preventDefault(); at = (at + (e.key === "ArrowDown" ? 1 : hits.length - 1)) % hits.length; mark(); }
  else if(e.key === "Enter"){ e.preventDefault(); pick(hits[at]); }
});
$("pS").onmousedown = function(e){ e.preventDefault(); };
$("pS").onclick = function(e){ var d = e.target.closest("[data-n]"); if(d) pick(d.getAttribute("data-n")); };
$("pK").onclick = function(e){ if(e.target.dataset.d){ $("pD").value = iso(today() + e.target.dataset.d * DAY); calc(); } };
$("pR").onclick = function(e){ if(e.target.id === "pY") copy(e.target, planText); };
$("pG").onclick = function(e){
  var x = e.target.dataset;
  if(x.k) OV.d[x.k] = +x.v;
  else if(x.a === "apply"){
    var sel = KEYS.filter(function(k){ return SEL[k]; });
    if(!sel.length) BMSG = "请先勾选要调整的日期";
    else if(BV === "" || !(+BV >= 0)) BMSG = "请先填写要设置的管数";
    else{ var v = Math.floor(+BV); sel.forEach(function(k){ OV.d[k] = v; }); SEL = {}; }
  }
  else if(x.a === "none") SEL = {};
  else if(x.a === "reset"){ OV.d = {}; SEL = {}; }
  else return;
  save("fl_ov", OV); calc();
};
$("pG").oninput = function(e){ if(e.target.id === "pB") BV = e.target.value; };
$("pG").addEventListener("focusin", function(e){ var t = e.target; if(t.id === "pB" || t.dataset.d) t.select(); });
$("pG").onchange = function(e){
  var t = e.target, x = t.dataset;
  if(x.c === "all") KEYS.forEach(function(k){ SEL[k] = t.checked; });
  else if(x.c) SEL[x.c] = t.checked;
  else if(x.d){ if(t.value === "") delete OV.d[x.d]; else OV.d[x.d] = Math.max(0, Math.floor(+t.value) || 0); save("fl_ov", OV); }
  else return;
  setTimeout(calc, 0);
};
["pF", "pQ", "pW", "pD"].forEach(function(i){
  var el = $(i), w = document.createElement("span"), b = document.createElement("button");
  w.className = "xw"; el.parentNode.insertBefore(w, el); w.appendChild(el);
  b.type = "button"; b.className = "xb"; b.dataset.f = i; b.textContent = "×"; b.setAttribute("aria-label", "清除此栏"); w.appendChild(b);
  b.onmousedown = function(e){ e.preventDefault(); };
  b.onclick = function(){ el.value = ""; el.dispatchEvent(new Event("input")); if(i !== "pD") el.focus(); };
});
["pQ", "pW", "pP", "pY_"].forEach(function(i){ $(i).addEventListener("focus", function(){ this.select(); }); });
$("pX").onclick = function(){
  ["pF", "pQ", "pW", "pD"].forEach(function(i){ $(i).value = ""; });
  $("pP").value = "3"; $("pU").value = "KG"; setYield(String(C.DEFAULT_YIELD));
  OV = {d:{}}; SEL = {}; BV = ""; BMSG = ""; save("fl_ov", OV); hide(); colors(); refresh();
};

/* 带 #q= 的分享链接: 一律打开查询页 */
function fromHash(){
  var hp = new URLSearchParams(location.hash.slice(1));
  if(!(hp.has("q") || hp.has("t") || hp.has("l"))) return false;
  q.value = hp.get("q") || ""; tubesEl.value = hp.get("t") || ""; loadEl.value = hp.get("l") || "";
  setYield(hp.get("y") || String(C.DEFAULT_YIELD));
  return true;
}
var sv = load("fl_plan") || {};
if(sv.pW === undefined) sv.pW = (load("fl_params") || {}).l;
if(sv.v !== 5) delete sv.pP;
["pF", "pQ", "pW", "pP", "pD"].forEach(function(i){ if(sv[i]) $(i).value = sv[i]; });
if(sv.pU) $("pU").value = sv.pU;
colors(sv.pC); $("pD").min = iso(today());
setYield(yieldText);
var shared = fromHash();
if(!shared){ var p = load("fl_params"); if(p){ tubesEl.value = p.t || ""; loadEl.value = p.l || ""; } }
var savedMode = ""; try{ savedMode = localStorage.getItem("fl_mode") || ""; }catch(e){}
mode(shared && q.value ? "" : savedMode);
refresh();
window.addEventListener("hashchange", function(){ if(fromHash()){ mode(""); shown = PAGE; refresh(); } });

var minN = Infinity;
rows.forEach(function(r){ [r.n060, r.n070].forEach(function(n){ if(n != null && n < minN) minN = n; }); });
$("foot").innerHTML = "数据更新于 " + esc(D.updated || "—") + " · 共 " + names.length + " 个布号 / " + rows.length + " 条记录<br>" +
  "带 P80 标记的耗时取 P80（样本 10 缸及以上），其余取中位数；每个数值至少基于 " + (isFinite(minN) ? minN : "若干") + " 个样本；预计轮数 = 24 ÷ 总耗时 − 0.1（保留1位小数，截断）<br>" +
  "日产成品(KG) = 排产管数 × 单管负载（落胚数，KG/管） × 预计轮数 × 成品系数（默认 0.9，可调）（四舍五入取整）<br>" +
  "日产成品(M) = 日产成品(KG) × 换算系数（按布号前缀匹配，未配置系数的布号不显示）";
})();
