/* MCR • नवीन मुख्य पान "Aurora Command" — v12
   मूळ portal() चालवून त्यातले इशारे (सर्व्हर, बॅकअप इ.) तसेच ठेवते; टाइल / आकडे काढून नवी मांडणी:
   रिंग-चार्ट सह प्रलंबित पॅनल, 6 महिन्यांचा आलेख, सर्वात जुने गुन्हे, आज करायचे, पो.स्टे.निहाय. */
(function () {
  'use strict';
  if (typeof portal !== 'function') return;
  var portal0 = portal, SVGNS = 'http://www.w3.org/2000/svg';

  function hmGo(k) {
    if (k === 'rp' || k === 'rpn' || k === 'rpp' || k === 'rpm' || k === 'rpo') { RP.top = k === 'rpp' ? 'pn' : k === 'rpm' ? 'rg' : k === 'rpo' ? 'ot' : 'nt'; return navTo('reports'); }
    if (k === 'pg') go('all', { type: '!AD' });
    else if (k === 'pm') go('all', { type: 'AD' });
    else if (k === 'pp') go('all', {});
    else if (k === 'dn') go('disp', { month: '1', type: '!AD' });
    else if (k === 'mc' || k === 'mca' || k === 'mcb') { NT.sf = k === 'mca' ? 'ok' : k === 'mcb' ? 'pend' : ''; navTo('nta'); }
    else if (k === 'nc' || k === 'na') { neDefSet(); NE.ad = k === 'na' ? 'm' : 'g'; NE.kind = ''; navTo('newe'); }
    else if (k === 'add') addMenu();
    else navTo(k);
  }

  /* रिंग: segs = [[value, className]] ; pathLength=100 */
  function ring(segs, total, r, sw, cls) {
    var C = '<svg viewBox="0 0 120 120"><circle class="bg" cx="60" cy="60" r="' + r + '" pathLength="100"' + (sw ? ' style="stroke-width:' + sw + '"' : '') + '/>', pos = 0, gap = segs.filter(function (s) { return s[0] > 0; }).length > 1 ? 4.2 : 0;
    segs.forEach(function (s) {
      if (s[0] <= 0) return;
      var len = Math.max(s[0] * 100 / (total || 1) - gap, 0.4);
      C += '<circle class="sg ' + s[1] + '" data-k="' + (s[2] || '') + '" cx="60" cy="60" r="' + r + '" pathLength="100" stroke-dasharray="' + len.toFixed(2) + ' 100" stroke-dashoffset="' + (-pos).toFixed(2) + '" style="stroke:var(--c);color:var(--c)' + (sw ? ';stroke-width:' + sw : '') + '"/>';
      pos += s[0] * 100 / (total || 1);
    });
    return C + '</svg>';
  }

  function monthsBack(ym, n) { var a = []; for (var i = n - 1; i >= 0; i--) a.push(ntAddM(ym, -i)); return a; }
  function mShort(ym) { return (NT_MON_L[+ym.slice(5, 7) - 1] || '').slice(0, 3); }

  function countUp(root) {
    qa(root, '[data-cu]').forEach(function (el) {
      var to = +el.dataset.cu, t0 = null, dur = 900; if (!to || (window.matchMedia && matchMedia('(prefers-reduced-motion:reduce)').matches)) { el.textContent = nf(to); return; }
      function step(t) { if (t0 === null) t0 = t; var p = Math.min((t - t0) / dur, 1), e = 1 - Math.pow(1 - p, 3); el.textContent = nf(Math.round(to * e)); if (p < 1 && el.isConnected) requestAnimationFrame(step); }
      requestAnimationFrame(step);
    });
  }

  function build() {
    var main = $('main'), root = main && main.firstElementChild; if (!root || root.querySelector('.hm')) return;
    var all = scopeRows().filter(function (o) { return !o.del; });
    var R = all.filter(function (o) { return inSec(o, 'all') && !o.ad; });
    var ad = all.filter(function (o) { return inSec(o, 'all') && o.ad; }).length;
    var P = ['-3', '3-6', '6-12', '12+'], K = { '-3': 'c1', '3-6': 'c2', '6-12': 'c3', '12+': 'c4' }, pc = {};
    P.forEach(function (p) { pc[p] = R.filter(function (o) { return o.per === p; }).length; });
    var tot = R.length, cy = D.today.slice(0, 4), cur = R.filter(function (o) { return String(o.year) === cy; }).length;
    var ym = rptYm(), dmL = all.filter(thisMonth), dmC = dmL.filter(function (o) { return !o.ad; }).length;
    var neC = all.filter(function (o) { var e = entryDate(o); return e && String(o.date).slice(0, 7) === ym && !o.ad; }).length;
    var mcL = NT.d && NT.list ? NT.list : null, mcPe = mcL ? mcL.filter(function (it) { return !it.ok; }).length : 0;
    var sc = can('all') ? 'सर्व पो.स्टे.' : esc(psName(D.ps)) + ' पो.स्टे.';

    var todo = [];
    qa(root, '.nt-todo button').forEach(function (b) {
      var s = b.querySelector('span'); todo.push({ k: b.dataset.pt, t: s ? (s.querySelector('b') || s).textContent : '', s: s && s.querySelector('small') ? s.querySelector('small').textContent : '', w: /warn/.test(b.className) });
    });

    /* 6 महिन्यांचा आलेख: नवीन गुन्हे (दाखल दिनांक) व निपटारे (निपटारा दिनांक) */
    var ms = monthsBack(ym, 6), newBy = {}, disBy = {}, mx = 1;
    ms.forEach(function (m) { newBy[m] = 0; disBy[m] = 0; });
    all.forEach(function (o) {
      if (o.ad) return; var m = String(o.date).slice(0, 7); if (m in newBy) newBy[m]++;
      if (o.status === 'CLOSED' && o.closeDate) { var d = String(typeof rptD === 'function' ? rptD(o) : o.closeDate).slice(0, 7); if (d in disBy) disBy[d]++; }
    });
    ms.forEach(function (m) { mx = Math.max(mx, newBy[m], disBy[m]); });

    /* सर्वात जुने प्रलंबित (१२+ महिने) */
    var old = R.filter(function (o) { return o.per === '12+'; }).sort(function (a, b) { return String(a.date) < String(b.date) ? -1 : 1; }).slice(0, 6);

    var h = '<div class="hm">' +
      '<section class="gl hm-hero"><div class="hm-hl"><span class="hm-eye">' + longDate(D.today) + ' • ' + sc + '</span><h2>' + greet() + ', ' + esc(D.user.name) + '</h2></div>' +
      '<div class="hm-tot"><div><span class="hm-lab">एकूण प्रलंबित गुन्हे</span><span class="hm-num" data-cu="' + tot + '">0</span></div>' +
      '<div class="hm-chips"><button data-hm="pg"><span>चालू वर्ष</span><b>' + nf(cur) + '</b></button><button data-hm="pg"><span>जुने वर्ष</span><b>' + nf(tot - cur) + '</b></button><button data-hm="pm"><span>मर्ग</span><b>' + nf(ad) + '</b></button></div></div>' +
      '<div class="hm-bar">' + P.map(function (p) { return '<i class="' + K[p] + '" style="flex:' + Math.max(pc[p], 0.5) + '"></i>'; }).join('') + '</div>' +
      '<div class="hm-leg">' + P.map(function (p) { return '<button class="' + K[p] + '" data-v9="per:' + p + '"><span>' + esc(PER_MR[p]) + '</span><b>' + nf(pc[p]) + '</b><em>' + Math.round(pc[p] * 100 / (tot || 1)) + '%</em></button>'; }).join('') + '</div></section>' +

      '<section class="hm-do">' + (can('w') ? '<button class="big gold" data-hm="add">' + ic('plus', 'l') + '<b>नवीन गुन्हा / निपटारा</b><small>गुन्हा नोंदवा किंवा निपटारा भरा</small></button>' : '') +
      '<button class="big" data-hm="pp">' + ic('list', 'l') + '<b>प्रलंबित यादी</b><small>सर्व प्रलंबित गुन्हे पाहा</small></button>' +
      '<button class="big" data-hm="rpn">' + ic('chart', 'l') + '<b>अहवाल</b><small>Noting, MCR Register, RDP</small></button>' +
      '<button class="big" data-hm="nta">' + ic('filecheck', 'l') + '<b>मंजुरी</b><small>' + (mcL ? nf(mcPe) + ' बाकी' : 'head मंजुरी') + '</small></button></section>' +

      '<section class="gl hm-mon"><h3><i></i>या महिन्याचे • ' + esc(ntMonL(ym)) + '</h3><div class="hm-sts">' +
      '<button class="hm-st" data-hm="nc"><span>नवीन दाखल गुन्हे</span><b>' + nf(neC) + '</b></button><button class="hm-st ok" data-hm="dn"><span>निपटारा झालेले</span><b>' + nf(dmC) + '</b></button><button class="hm-st' + (mcPe ? ' warn' : '') + '" data-hm="mcb"><span>मंजुरी बाकी</span><b>' + (mcL ? nf(mcPe) : '…') + '</b></button></div></section>' +

      '<section class="gl hm-act"><h3><i></i>आज करायचे</h3>' + (todo.length ? '<div class="hm-todo">' + todo.map(function (t) { return '<button class="' + (t.w ? 'warn' : '') + '" data-hm="' + t.k + '"><span><b>' + esc(t.t) + '</b>' + (t.s ? '<small>' + esc(t.s) + '</small>' : '') + '</span>' + ic('chev', 's') + '</button>'; }).join('') + '</div>' : '<p class="hm-none">सध्या काही बाकी नाही ✓</p>') + '</section>' +

      '<section class="gl hm-crit"><h3><i></i>सर्वात जुने प्रलंबित गुन्हे</h3>' + (old.length ? '<div class="hm-list">' + old.map(function (o) {
        return '<button data-open="' + esc(o.id) + '"><span class="hm-av">' + esc(String(psName(o.ps)).slice(0, 4)) + '</span><span><b>अप. ' + esc(o.crno + '/' + o.year) + '</b><small>' + esc(o.kalam || '') + (o.reason ? ' • ' + esc(o.reason) : '') + '</small></span><span class="hm-age">' + (o.am || 0) + ' महिने</span></button>'; }).join('') + '</div>' : '<p class="hm-none">१ वर्षावरील प्रलंबित गुन्हा नाही ✓</p>') + '</section>';

    var pss = (D.psList || []).filter(function (p) { return R.some(function (o) { return o.ps === p; }); });
    if (pss.length > 1) h += '<section class="gl hm-ps" style="padding:22px 24px"><h3><i></i>पो.स्टे.निहाय प्रलंबित</h3><div class="hm-pst">' + pss.map(function (ps) {
      var r = R.filter(function (o) { return o.ps === ps; }), n = r.length;
      return '<button data-v9="ps:' + ps + '"><span class="hm-pn"><b>' + esc(psName(ps)) + '</b><em>' + nf(n) + '</em></span><span class="hm-bar sm">' + P.map(function (p) { return '<i class="' + K[p] + '" style="flex:' + Math.max(r.filter(function (o) { return o.per === p; }).length, 0.4) + '"></i>'; }).join('') + '</span></button>';
    }).join('') + '</div></section>';
    h += '</div>';

    ['.hello', '#ntTiles', '.ord-hint', '.v9cc', '.nt-h3', '.nt-todo'].forEach(function (s) { qa(root, s).forEach(function (e) { e.remove(); }); });
    root.insertAdjacentHTML('beforeend', h);
    qa(root, '[data-hm]').forEach(function (b) { b.onclick = function () { if (typeof snd === 'function') snd('tap'); hmGo(b.dataset.hm); }; });
    qa(root, '[data-v9]').forEach(function (b) { b.onclick = function (e) { e.stopPropagation(); var q = b.dataset.v9.split(':'), f = {}; f[q[0]] = q.slice(1).join(':'); go('all', f); }; });
    qa(root, '[data-open]').forEach(function (b) { b.onclick = function () { var o = byId(b.dataset.open); if (o) detail(o); }; });
    countUp(root);
  }

  portal = function () { portal0.apply(this, arguments); try { build(); } catch (e) { if (window.console) console.warn('home2', e); } };
})();
