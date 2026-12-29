/* 纯计算函数: 不读写页面, 页面与 tests.html 共用 */
(function(root){
"use strict";
var DAY = 864e5, DEFAULT_YIELD = 0.9, MAX_DAYS = 200;
/* 后整+QA完成后隔几天交货: 1 = 次日出货(工厂实际), 0 = 当天出货; "可走货"按实际可出货日计 */
var SHIP_LAG = 1;
/* 出缸当天就开始后整+QA, 算第 1 天。lead = 染色日到可出货日的天数 */
function leadDays(P){ return Math.max(P - 1, 0) + SHIP_LAG; }

/* 数字输入: "5,000"=5000 (千分位), "225,5"=225.5 (小数逗号)。
   "5.000" 可能是越南式千分位, 有歧义, 视为无效。无效返回 NaN。 */
function parseNum(v){
  var s = String(v == null ? "" : v).replace(/\s+/g, "");
  if(/^[1-9]\d{0,2}(,\d{3})+(\.\d+)?$/.test(s)) return Number(s.replace(/,/g, ""));
  if(/^[1-9]\d{0,2}(\.\d{3})+$/.test(s)) return NaN;
  if(/^(\d+([.,]\d*)?|[.,]\d+)$/.test(s)) return Number(s.replace(",", "."));
  return NaN;
}
function positive(v){ var n = parseNum(v); return n > 0 ? n : null; }
function validYield(v){ var n = parseNum(v); return n > 0 && n <= 1 ? n : null; }
function fix(v){ return +v.toFixed(6); }
function whole(v){ return Math.round(fix(v)); }

function groupByFabric(rows){
  var g = {};
  rows.forEach(function(r){ (g[r.fabric] = g[r.fabric] || []).push(r); });
  return g;
}
/* KG->M 系数: 布号以 clothNo 开头即匹配, 多个匹配取最长 */
function cfOf(table, fabric){
  var f = String(fabric).toUpperCase(), best = null, len = 0;
  (table || []).forEach(function(x){
    var k = String(x.clothNo || "").trim().toUpperCase(), v = Number(x.cf);
    if(k && v > 0 && f.indexOf(k) === 0 && k.length >= len){ best = v; len = k.length; }
  });
  return best;
}
/* 日产成品(KG) = 管数 × 单管负载 × 轮数 × 成品系数 */
function dailyOutput(tubes, load, rounds, y){ return whole(tubes * load * rounds * y); }
/* 待染胚布(KG) = 成品(KG) ÷ 成品系数 */
function greigeKg(finishedKg, y){ return finishedKg / y; }

/* 排程。o: {qtyKg 成品, load, rounds, qa 后整+QA天数, today, due (UTC毫秒), yield, overrides{日期:管数}} */
function plan(o){
  var y = o["yield"], kg = greigeKg(o.qtyKg, y), P = Math.ceil(o.qa), ov = o.overrides || {}, lead = leadDays(P);
  var available = Math.floor((o.due - o.today) / DAY) - lead + 1, D = Math.max(available, 0);
  var need = Math.ceil(fix(kg / o.load)), each = fix(D * o.rounds);
  var min = each > 0 ? Math.ceil(need / each) : 0, tubes = min || need;
  var done = 0, cums = [0], rows = [], k;
  function shipAt(day){ return whole(cums[Math.max(0, Math.min(day - lead, cums.length - 1))] * y); }
  function iso(t){ return new Date(t).toISOString().slice(0, 10); }

  for(k = 1; k <= MAX_DAYS && done < need; k++){
    var t = o.today + (k - 1) * DAY, key = iso(t), T = key in ov ? ov[key] : tubes;
    var cap = T * o.rounds, b = Math.min(need - done, cap);
    done += b;
    var cum = Math.min(kg, done * o.load);
    cums.push(cum);
    rows.push({type:"dye", time:t, key:key, tubes:T, get:cum - cums[k - 1], cum:cum,
               ship:shipAt(k), pct:Math.round(cum / kg * 100), partial:b < cap - 1e-9, edited:key in ov});
  }
  var full = done >= need, d = rows.length;
  /* 染完后继续列出后整+QA的日期, 直到全部可走货 */
  if(full) for(k = d + 1; k <= d + lead; k++){
    rows.push({type:"qa", out:k > d + lead - SHIP_LAG, time:o.today + (k - 1) * DAY, cum:kg, ship:shipAt(k), pct:100});
  }
  var lastDye = o.today + (d - 1) * DAY, shipDate = o.today + (d - 1 + lead) * DAY;
  return {kg:kg, need:need, P:P, available:D, min:min, tubes:tubes, rows:rows, dyeDays:d, full:full,
          lastDye:lastDye, shipDate:shipDate, late:Math.round((shipDate - o.due) / DAY),
          lead:lead, latestStart:o.due - (d - 1 + lead) * DAY};
}

var api = {SHIP_LAG:SHIP_LAG, DAY:DAY, DEFAULT_YIELD:DEFAULT_YIELD, parseNum:parseNum, positive:positive, validYield:validYield,
           whole:whole, groupByFabric:groupByFabric, cfOf:cfOf, dailyOutput:dailyOutput, greigeKg:greigeKg, plan:plan};
if(typeof module !== "undefined" && module.exports) module.exports = api; else root.FabricCalc = api;
})(this);
